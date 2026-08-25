#!/usr/bin/env tsx
/**
 * Downloads CRREM v2.05 XLSX files and converts them to per-country JSON.
 * Run: CRREM_PATHWAYS_URL=... CRREM_EMISSIONS_URL=... CRREM_POSTAL_URL=... npm run convert
 *
 * All three XLSX files use a wide/matrix layout: header row contains year columns,
 * data rows contain country/type info + per-year values.
 */
import { writeFile, mkdir } from "node:fs/promises";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { createHash } from "node:crypto";
import * as XLSX from "xlsx";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const DATA = join(ROOT, "data");

const BASE = "https://crrem.org/wp-content/uploads/crrem-library";

function validateCrremUrl(url: string): string {
  const parsed = new URL(url);
  if (parsed.protocol !== "https:") throw new Error(`CRREM URL must use HTTPS: ${url}`);
  if (!parsed.hostname.endsWith("crrem.org")) throw new Error(`CRREM URL must be on crrem.org: ${url}`);
  return url;
}

function sanitizeString(s: string): string {
  return s.replace(/[<>"'&]/g, "");
}

const URLS = {
  pathways: validateCrremUrl(process.env.CRREM_PATHWAYS_URL ?? `${BASE}/pathways-v2.05.xlsx`),
  emissions: validateCrremUrl(process.env.CRREM_EMISSIONS_URL ?? `${BASE}/emission-factors-v2.05.xlsx`),
  postal: validateCrremUrl(process.env.CRREM_POSTAL_URL ?? `${BASE}/postal-code-lookup-v2.05.xlsx`),
};

// Expected SHA-256 hashes for XLSX files (verify after download to detect tampering)
// Update these when upgrading CRREM data versions.
const EXPECTED_SHA256: Record<string, string | undefined> = {
  pathways: process.env.CRREM_PATHWAYS_SHA256,
  emissions: process.env.CRREM_EMISSIONS_SHA256,
  postal: process.env.CRREM_POSTAL_SHA256,
}

async function verifyHash(name: string, buffer: ArrayBuffer): Promise<void> {
  const expected = EXPECTED_SHA256[name]
  if (!expected) return  // Skip verification if no hash configured
  const actual = createHash("sha256").update(Buffer.from(buffer)).digest("hex")
  if (actual !== expected.toLowerCase()) {
    throw new Error(`SHA-256 mismatch for ${name}: expected ${expected}, got ${actual}`)
  }
}

// Local file overrides (skip download + hash verification for local files):
// CRREM_PATHWAYS_FILE / CRREM_EMISSIONS_FILE / CRREM_POSTAL_FILE
const LOCAL_FILES: Record<string, string | undefined> = {
  pathways: process.env.CRREM_PATHWAYS_FILE,
  emissions: process.env.CRREM_EMISSIONS_FILE,
  postal: process.env.CRREM_POSTAL_FILE,
};

async function downloadXlsx(url: string, name: string): Promise<XLSX.WorkBook> {
  const localPath = LOCAL_FILES[name];
  if (localPath) {
    console.log(`  Reading local file ${localPath}`);
    const { readFile } = await import("node:fs/promises");
    return XLSX.read(await readFile(localPath), { type: "buffer" });
  }
  console.log(`  Downloading ${url.slice(0, 80)}...`);
  const res = await fetch(url);
  if (!res.ok) throw new Error(`HTTP ${res.status}: ${url}`);
  const buffer = await res.arrayBuffer();
  await verifyHash(name, buffer);
  return XLSX.read(buffer, { type: "buffer" });
}

// Region-resolved countries: Country column → ISO2 file name.
// These rows carry a sub-national Region Code (eGRID subregion + climate
// zone for US; province/territory for Canada; NCC climate zone for
// Australia) instead of a plain ISO2 code in the "Region Code" column.
// Originally NA-only (CRREM North America project: US/Canada); Australia's
// NCC Zone 1-7 rows use the exact same wide-sheet layout (national row keyed
// "AUS", regional rows keyed "NCC Zone N"), so it slots into the same branch
// rather than needing its own parsing path (P2-38).
const REGIONAL_COUNTRIES: Record<string, string> = { USA: "US", CANADA: "CA", AUSTRALIA: "AU" };

// Emission-factors sheet: some APAC countries' "Code" column carries the
// full country name instead of an ISO2 code (e.g. "Australia", "Hong Kong",
// "Japan"), so they fail the iso2.length === 2 check the general branch
// uses. Australia's national row (Region="APAC", Code="Australia") is a
// real, single flat value directly comparable to any EU country's file, so
// it is mapped here explicitly. This is intentionally national-only: the
// same sheet also carries real NEM-subregion rows (Region="Australia
// (Subregions)"), but EmissionData in crrem-mcp is a flat
// Record<year, number> with no regional axis, so subregion figures aren't
// converted here (out of scope — would need a consumer-side schema change,
// not this task's converter change). Other APAC countries with the same
// full-name-as-code quirk (Hong Kong, Japan, etc.) are deliberately left
// unconverted — P2-38 is Australia-only.
const EMISSIONS_NAME_TO_ISO2: Record<string, string> = { AUSTRALIA: "AU" };

/**
 * Parse a wide-format sheet where:
 *   - There is a header row containing year numbers (integers) as column headers
 *   - Rows before the header are metadata/instructions
 * Returns: array of objects with all header keys + year keys as numbers.
 */
function parseWideSheet(wb: XLSX.WorkBook, sheetName: string): { headers: string[]; years: number[]; rows: unknown[][] } {
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error(`Sheet "${sheetName}" not found. Available: ${wb.SheetNames.join(", ")}`);
  const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null }) as unknown[][];

  // Find the header row: the row that contains year numbers (e.g. 2020..2050)
  let headerRowIdx = -1;
  for (let i = 0; i < raw.length; i++) {
    const row = raw[i] as unknown[];
    const yearCount = row.filter((v) => typeof v === "number" && v >= 2020 && v <= 2060).length;
    if (yearCount > 5) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx === -1) throw new Error(`Could not find header row in sheet "${sheetName}"`);

  const headerRow = raw[headerRowIdx] as unknown[];
  const headers: string[] = [];
  const yearCols: number[] = []; // column indices of year columns
  const years: number[] = [];

  for (let c = 0; c < headerRow.length; c++) {
    const v = headerRow[c];
    if (typeof v === "number" && v >= 2020 && v <= 2060) {
      yearCols.push(c);
      years.push(v);
    } else if (typeof v === "string" && v.trim()) {
      headers.push(v.trim());
    } else {
      headers.push(`col_${c}`);
    }
  }

  const dataRows = raw.slice(headerRowIdx + 1).filter((row) => {
    const r = row as unknown[];
    return r.some((v) => v !== null && v !== undefined && v !== "");
  });

  // Reconstruct rows as arrays where we know which columns are text vs year
  const textColCount = headers.length; // text columns come before year columns
  return {
    headers,
    years,
    rows: dataRows.map((row) => {
      const r = row as unknown[];
      // text values first, then year values
      const textVals = r.slice(0, textColCount);
      const yearVals = yearCols.map((c) => r[c]);
      return [...textVals, ...yearVals];
    }),
  };
}

async function convertPathways() {
  const carbon: Record<string, Record<string, Record<number, number>>> = {};
  const energy: Record<string, Record<string, Record<number, number>>> = {};
  // Region-resolved countries (US/CA/AU): country → propertyType → regionCode → year → value
  const regionalCarbon: Record<string, Record<string, Record<string, Record<number, number>>>> = {};
  const regionalEnergy: Record<string, Record<string, Record<string, Record<number, number>>>> = {};

  const wb = await downloadXlsx(URLS.pathways, "pathways");
  console.log("  Sheets:", wb.SheetNames.join(", "));

  // Parse CO2 and EUI pathways (sqm versions)
  const co2Sheet = parseWideSheet(wb, "CO2 Pathways (sqm)");
  console.log("  CO2 headers:", co2Sheet.headers.join(", "));

  for (const row of co2Sheet.rows) {
    // Headers: Region, Country, Region Code, Property Type, Abbreviation, Code, Unit, ...years
    const iso2 = String(row[2] ?? "").toUpperCase().trim(); // "Region Code" = ISO2
    const propType = String(row[3] ?? "").toLowerCase().replace(/\s+/g, "_").trim();
    const regionalIso = REGIONAL_COUNTRIES[String(row[1] ?? "").toUpperCase().trim()];
    if (regionalIso && propType) {
      const regionCode = String(row[2] ?? "").trim();
      if (!regionCode) continue;
      for (let y = 0; y < co2Sheet.years.length; y++) {
        const year = co2Sheet.years[y];
        const val = Number(row[co2Sheet.headers.length + y]);
        if (!isNaN(val)) ((((regionalCarbon[regionalIso] ??= {})[propType] ??= {})[regionCode] ??= {})[year]) = val;
      }
      continue;
    }
    if (!iso2 || !propType || iso2.length !== 2) continue;

    for (let y = 0; y < co2Sheet.years.length; y++) {
      const year = co2Sheet.years[y];
      const val = Number(row[co2Sheet.headers.length + y]);
      if (!isNaN(val) && val !== null) {
        (((carbon[iso2] ??= {})[propType] ??= {})[year]) = val;
      }
    }
  }

  const euiSheet = parseWideSheet(wb, "EUI Pathways kWh (sqm)");
  console.log("  EUI headers:", euiSheet.headers.join(", "));

  for (const row of euiSheet.rows) {
    const iso2 = String(row[2] ?? "").toUpperCase().trim();
    const propType = String(row[3] ?? "").toLowerCase().replace(/\s+/g, "_").trim();
    const regionalIso = REGIONAL_COUNTRIES[String(row[1] ?? "").toUpperCase().trim()];
    if (regionalIso && propType) {
      const regionCode = String(row[2] ?? "").trim();
      if (!regionCode) continue;
      for (let y = 0; y < euiSheet.years.length; y++) {
        const year = euiSheet.years[y];
        const val = Number(row[euiSheet.headers.length + y]);
        if (!isNaN(val)) ((((regionalEnergy[regionalIso] ??= {})[propType] ??= {})[regionCode] ??= {})[year]) = val;
      }
      continue;
    }
    if (!iso2 || !propType || iso2.length !== 2) continue;

    for (let y = 0; y < euiSheet.years.length; y++) {
      const year = euiSheet.years[y];
      const val = Number(row[euiSheet.headers.length + y]);
      if (!isNaN(val) && val !== null) {
        (((energy[iso2] ??= {})[propType] ??= {})[year]) = val;
      }
    }
  }

  // Merge carbon + energy into combined per-country files
  const allCountries = new Set([...Object.keys(carbon), ...Object.keys(energy)]);
  await mkdir(join(DATA, "pathways"), { recursive: true });

  for (const iso2 of allCountries) {
    const countryData: Record<string, Record<number, { carbon_kgco2_m2yr: number; energy_kwh_m2yr: number }>> = {};
    const types = new Set([...Object.keys(carbon[iso2] ?? {}), ...Object.keys(energy[iso2] ?? {})]);
    for (const type of types) {
      const carbonYears = carbon[iso2]?.[type] ?? {};
      const energyYears = energy[iso2]?.[type] ?? {};
      const allYears = new Set([...Object.keys(carbonYears), ...Object.keys(energyYears)].map(Number));
      countryData[type] = {};
      for (const year of allYears) {
        countryData[type][year] = {
          carbon_kgco2_m2yr: carbonYears[year] ?? 0,
          energy_kwh_m2yr: energyYears[year] ?? 0,
        };
      }
    }
    await writeFile(join(DATA, "pathways", `${iso2}.json`), JSON.stringify(countryData));
  }

  // Region-resolved country files: {propertyType: {regionCode: {year: {carbon, energy}}}}
  const regionalCountries = new Set([...Object.keys(regionalCarbon), ...Object.keys(regionalEnergy)]);
  for (const iso2 of regionalCountries) {
    const countryData: Record<string, Record<string, Record<number, { carbon_kgco2_m2yr: number; energy_kwh_m2yr: number }>>> = {};
    const regionSet = new Set<string>();
    const types = new Set([...Object.keys(regionalCarbon[iso2] ?? {}), ...Object.keys(regionalEnergy[iso2] ?? {})]);
    for (const type of types) {
      const regions = new Set([
        ...Object.keys(regionalCarbon[iso2]?.[type] ?? {}),
        ...Object.keys(regionalEnergy[iso2]?.[type] ?? {}),
      ]);
      countryData[type] = {};
      for (const region of regions) {
        regionSet.add(region);
        const carbonYears = regionalCarbon[iso2]?.[type]?.[region] ?? {};
        const energyYears = regionalEnergy[iso2]?.[type]?.[region] ?? {};
        const allYears = new Set([...Object.keys(carbonYears), ...Object.keys(energyYears)].map(Number));
        countryData[type][region] = {};
        for (const year of allYears) {
          countryData[type][region][year] = {
            carbon_kgco2_m2yr: carbonYears[year] ?? 0,
            energy_kwh_m2yr: energyYears[year] ?? 0,
          };
        }
      }
    }
    await writeFile(join(DATA, "pathways", `${iso2}.json`), JSON.stringify(countryData));
    // Region metadata for discovery: sorted region codes + per-type availability
    const regionsMeta = {
      country: iso2,
      regions: [...regionSet].sort(),
      regionsByPropertyType: Object.fromEntries(
        [...types].sort().map((t) => [t, Object.keys(countryData[t]).sort()])
      ),
    };
    await writeFile(join(DATA, "pathways", `${iso2}-regions.json`), JSON.stringify(regionsMeta));
    console.log(`  ✓ Regional pathways ${iso2}: ${types.size} property types × ${regionSet.size} regions`);
  }

  console.log(`  ✓ Pathways: ${allCountries.size} countries (+${regionalCountries.size} region-resolved)`);
  return { carbon, energy };
}

async function convertEmissions() {
  const data: Record<string, Record<number, number>> = {};

  const wb = await downloadXlsx(URLS.emissions, "emissions");
  console.log("  Sheets:", wb.SheetNames.join(", "));

  // Electricity grid emission factors (wide format)
  const efSheet = parseWideSheet(wb, "Emission Factors");
  console.log("  EF headers:", efSheet.headers.join(", "));

  for (const row of efSheet.rows) {
    // Headers: Region, Code, Country — Code is ISO2 for most countries.
    // Some APAC countries carry the full country name in Code instead
    // (e.g. "Australia", "Hong Kong", "Japan") — map only the ones this
    // task covers via EMISSIONS_NAME_TO_ISO2 (Australia's national row);
    // real NEM-subregion rows for Australia are skipped (see comment on
    // EMISSIONS_NAME_TO_ISO2 above) since they have no flat-value home in
    // this output shape.
    const rawCode = String(row[1] ?? "").toUpperCase().trim();
    const iso2 = rawCode.length === 2 ? rawCode : EMISSIONS_NAME_TO_ISO2[rawCode];
    if (!iso2) continue;

    const countryEF: Record<number, number> = {};
    for (let y = 0; y < efSheet.years.length; y++) {
      const year = efSheet.years[y];
      const val = Number(row[efSheet.headers.length + y]);
      if (!isNaN(val) && val !== null) {
        countryEF[year] = val;
      }
    }
    if (Object.keys(countryEF).length > 0) {
      data[iso2] = countryEF;
    }
  }

  await mkdir(join(DATA, "emissions"), { recursive: true });
  for (const [iso2, content] of Object.entries(data)) {
    await writeFile(join(DATA, "emissions", `${iso2}.json`), JSON.stringify(content));
  }

  console.log(`  ✓ Emissions: ${Object.keys(data).length} countries`);
  return data;
}

async function convertPostal() {
  const us: Record<string, Record<string, { climate_zone: string; region: string }>> = {};
  const au: Record<string, { climate_zone: string; region: string }> = {};
  const ca: Record<string, { climate_zone: string; region: string }> = {};

  const wb = await downloadXlsx(URLS.postal, "postal");
  console.log("  Sheets:", wb.SheetNames.join(", "));

  // US: columns: Zip, State, ASHRAE Climate Zone, ASHRAE Moisture Regime, GEA Region, CBECS Climate Zone
  {
    const ws = wb.Sheets["US_Zip_GEA_ClimateZone"];
    const dataRows = XLSX.utils.sheet_to_json(ws, { defval: null }) as Record<string, unknown>[];
    console.log(`  US keys:`, Object.keys(dataRows[0] ?? {}).join(", "));
    for (const row of dataRows) {
      const zip = String(row["Zip"] ?? "").trim().padStart(5, "0");
      const state = sanitizeString(String(row["State"] ?? "").trim());
      const zone = sanitizeString(String(row["ASHRAE Climate Zone"] ?? "").trim());
      if (!zip || !zone) continue;
      const bucket = zip[0] ?? "0";
      ((us[bucket] ??= {})[zip]) = { climate_zone: zone, region: state };
    }
  }

  // Australia: columns: postcode, ncc_climate_zone, zone_description, CRREM Pathway
  {
    const ws = wb.Sheets["AUS_Postcode_ClimateZone"];
    const dataRows = XLSX.utils.sheet_to_json(ws, { defval: null }) as Record<string, unknown>[];
    for (const row of dataRows) {
      const postal = String(row["postcode"] ?? "").trim();
      const zone = sanitizeString(String(row["ncc_climate_zone"] ?? "").trim());
      const region = sanitizeString(String(row["zone_description"] ?? "").trim());
      if (!postal || !zone) continue;
      au[postal] = { climate_zone: zone, region };
    }
  }

  // Canada: columns: FSA Prefix, Province / Territory, Region, CRREM Pathway
  {
    const ws = wb.Sheets["CAN_FSA_Province"];
    const dataRows = XLSX.utils.sheet_to_json(ws, { defval: null }) as Record<string, unknown>[];
    for (const row of dataRows) {
      const fsa = String(row["FSA Prefix"] ?? "").trim();
      const province = sanitizeString(String(row["Province / Territory"] ?? "").trim());
      const region = sanitizeString(String(row["Region"] ?? "").trim());
      if (!fsa) continue;
      ca[fsa] = { climate_zone: region, region: province };
    }
  }

  await mkdir(join(DATA, "postal", "US"), { recursive: true });
  for (const [bucket, content] of Object.entries(us)) {
    await writeFile(join(DATA, "postal", "US", `${bucket}.json`), JSON.stringify(content));
  }
  await writeFile(join(DATA, "postal", "AU.json"), JSON.stringify(au));
  await writeFile(join(DATA, "postal", "CA.json"), JSON.stringify(ca));

  const usTotal = Object.values(us).reduce((s, v) => s + Object.keys(v).length, 0);
  const total = usTotal + Object.keys(au).length + Object.keys(ca).length;
  console.log(`  ✓ Postal: ${total} entries (US: ${usTotal}, AU: ${Object.keys(au).length}, CA: ${Object.keys(ca).length})`);
}

// CRREM_ONLY=pathways|emissions|postal limits conversion to one dataset
// (useful to avoid churning unrelated files when only one source changed).
const only = process.env.CRREM_ONLY;
if (!only || only === "pathways") {
  console.log("\n📥 Converting pathways...");
  await convertPathways();
}
if (!only || only === "emissions") {
  console.log("\n📥 Converting emissions...");
  await convertEmissions();
}
if (!only || only === "postal") {
  console.log("\n📥 Converting postal...");
  await convertPostal();
}
console.log("\n✅ Done — JSON files written to data/");
