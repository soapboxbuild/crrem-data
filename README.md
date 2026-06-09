# CRREM Pathways Data

CRREM v2.05 decarbonization pathways, emission factors, and postal climate zone data structured for AI agent consumption.

## Structure

```
data/
  pathways/{country}.json     — { property_type: { year: { carbon_kgco2_m2yr, energy_kwh_m2yr } } }
  emissions/{country}.json    — { carrier: { year: emission_factor_kgco2_kwh } }
  postal/US/{bucket}.json     — { postal_code: { climate_zone, region } } (split by first ZIP digit)
  postal/AU.json
  postal/CA.json
```

Country codes are ISO-2 uppercase. Years run 2020–2050. Property types follow CRREM v2.05 naming (office, retail, residential, ...).

## Using with Claude Code / opencode

The GitHub MCP lets agents read these files directly. See the CRREM skill at `~/.claude/skills/crrem/SKILL.md`.

## Updating

CRREM releases quarterly. Run the converter to refresh:

```bash
CRREM_PATHWAYS_URL=<url> CRREM_EMISSIONS_URL=<url> CRREM_POSTAL_URL=<url> npm run convert
```

Then commit and push the updated `data/` files.

## Source

[CRREM Foundation](https://crrem.org/library/pathways-datasets/) — v2.05, open access.
