# Read-only spreadsheet queries in chat

This opt-in reader gives a tool-capable primary chat agent a way to inspect tables when Run Code is unavailable. It is disabled by default. Allow only endpoints whose models support function calling. Set the exact endpoint names in `librechat.yaml` and restart the API with the updated configuration.

```yaml
spreadsheetParsing:
  tabularReaderEndpoints: ["openAI"]
```

Remove the setting and restart to restore the usual text path. No migration or external service is required. The setting affects interactive turns, including eligible owner-scoped attachments reloaded from visible history. Explicit upload destinations and delivery overrides take precedence. Agents using Code Interpreter retain their existing route.

## Example

Attach an XLSX containing Region in column A and Revenue in column B. Ask the agent to sum stored revenue by region and report missing values. The model receives short references instead of the full text of eligible tables. The server checks the owner, tenant and current attachment set before accessing the file. The primary agent can call `read_attachment_table` directly. Subagents receive no reader permission.

- `list` returns the references available to the current turn. References expire with the turn.
- `describe` returns sheet names, range and headers. Sheet and header numbers start at one.
- `rows` returns stored and displayed values for up to 30 rows, with optional column and filter selection.
- `aggregate` reports numeric counts, sums, means, minima, maxima and missing or unusable cells. Select up to 16 columns by letter and optionally group on up to three. Specify `it` or `en` for text numbers. Inequality filters use dot decimals for thresholds.
- `compare` compares two complete sheets by address, type, value and formula, including headers. It does not align by key or compare formatting.

## Boundaries

The reader uses the existing resource-limited spreadsheet worker. The original upload must still pass content policy, storage, parsing and file admission checks. Counts and byte limits apply as before. Query output is capped at 16 KiB. Reduce the selection if needed. No model-supplied path, URL, SQL or program is accepted.

XLSX uses the original object from local, Azure Blob or S3 storage. CSV uses the text already decoded at upload. Both require an owner-scoped message attachment with readable text. Missing objects or denied queries produce an error. Reattach the original if necessary. Only enable the feature where the storage adapter retains the original file and the endpoint can handle tools.

Rows include hidden data. Formulas use cached results, which may be stale. Missing cached values are reported separately. Numeric dates are excluded from aggregates. Results are returned as JSON numbers within JavaScript numeric precision. A cropped range at the end of an otherwise empty sheet still has to meet the parser's traversal limits. Never treat a query result as proof that an entire workbook was validated.
