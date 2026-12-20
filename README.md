# doc-generator

Generate Technical Design Documents from structured JSON.

The content contract and section order follow the current Cursor **Technical Design Document (TDD)** rule.

## Quick start

```bash
cd doc-generator
npm install
npm run generate:example
```

Output lands in `output/` as both `.docx` and `.md`.

## Generate a document

1. Copy the example JSON and fill your content:

```bash
cp examples/tdd.example.json examples/my-feature.json
```

2. Run:

```bash
npm run generate -- --type tdd --input examples/my-feature.json --out output
```

Optional file name:

```bash
npm run generate -- --type tdd --input examples/my-feature.json --out output --name my-feature-tdd.docx
```

## Supported types

| Type | Purpose |
|------|---------|
| `tdd` | Technical Design Document aligned with the current TDD rule |
| `backend-design` | Alias of `tdd` for older generate commands |

## Content contract (`tdd`)

Document only behavior confirmed by the implementation. If something cannot be confirmed, use `To be confirmed`.

Required sections:

1. Purpose  
2. Business Rules  
3. Database Design (`Table | Operation | Purpose`)  
4. API Design (`Method | Endpoint | Purpose`)  
5. Validation Rules  
6. Processing Flow  
7. Error Handling  

Optional sections, omitted when not applicable:

8. Integrations  
9. Security  

Do not include request/response schemas, full column lists, Configuration & Dependencies, or extra sections unless they are essential.

```json
{
  "title": "Feature Name",
  "purpose": {
    "summary": "What the feature/module does.",
    "objective": "Primary objective."
  },
  "businessRules": ["Confirmed business rule"],
  "database": [
    {
      "table": "table_name",
      "operation": "CREATE / UPDATE / READ / DELETE",
      "purpose": "Brief purpose"
    }
  ],
  "apis": [
    {
      "method": "POST",
      "endpoint": "/api/example",
      "purpose": "Brief purpose"
    }
  ],
  "validationRules": ["Required field, format, range, or duplicate check"],
  "processingFlow": [
    {
      "name": "Flow name",
      "steps": ["Start from the API or cron entry point", "Call the service", "Write the result"]
    }
  ],
  "integrations": [
    {
      "service": "External service",
      "communication": "HTTP endpoint or other method",
      "purpose": "Why the integration exists"
    }
  ],
  "errorHandling": ["How the failure is handled, logged, retried, or returned"],
  "security": ["Confirmed authentication, authorization, or sensitive-data handling"]
}
```

`purpose` may also be a single string. `processingFlow` may be a flat array of step strings.

Sample inputs:

- `examples/tdd.example.json`
- `examples/wrong-gps-cron-tdd.json`

## Project layout

```text
doc-generator/
  examples/                 # sample JSON content
  output/                   # generated .docx and .md (gitignored)
  src/
    cli.js                  # command line entry
    index.js                # public API
    styles.js               # shared Word branding/layout
    schemas/                # content validation
    generators/             # type → document mappers
```

## Use with Cursor

Keep this folder in the workspace. Ask for a TDD; the agent should:

1. Analyze the implementation and write a JSON content file under `examples/` (or a feature folder)
2. Run `npm run generate -- --type tdd ...`
3. Hand you the `.md` and `.docx` from `output/`

## Add a new document type later

1. Add `src/schemas/<type>.js`
2. Add `src/generators/<type>.js`
3. Register it in `src/index.js` under `GENERATORS`
