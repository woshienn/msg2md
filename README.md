# msg2md

Local tool to export Outlook emails into Markdown files.

## Current status

- Phase 1 complete: subject normalization and subject-based grouping
- Phase 2 in progress: markdown rendering for grouped messages

## Requirements

- Python 3.12+
- pytest

## Run tests

```bash
python3 -m pytest -q
```

## Implemented behavior (phase 1)

- Normalize subjects by stripping `RE:` / `FW:` / `FWD:` prefixes
- Group emails by normalized subject
- Split grouped thread parts when:
  - time gap exceeds 30 days, or
  - participant overlap is below 50%

## Next steps

- Render grouped emails into `.md` files
- Add attachment metadata sections
- Add state-based incremental export
