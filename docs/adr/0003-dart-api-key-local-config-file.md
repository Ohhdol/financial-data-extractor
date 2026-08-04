# 0003: DART API key auto-load via local config file

Status: Accepted

## Context

Currently the DART API key must be pasted manually into the GUI on first use each session. A stray `DART API KEY.rtf` sits at the repo root, untracked by git but also not listed in `.gitignore` (confirmed via `git status --porcelain`) — a latent risk of accidentally committing a real API key.

## Decision

Store the key in a local, gitignored config file (e.g. `dart_config.json`) that `main.py` reads on startup to pre-fill the DART key field. If the file doesn't exist (e.g. fresh clone), fall back to the existing manual-paste behavior. Add the config filename to `.gitignore`. Delete or gitignore `DART API KEY.rtf` as part of this migration.

## Consequences / rejected alternatives

- Rejected: hardcoding the key into source — even though the repo is private, keeping it out of source means rotating the key never requires a code change or risks a future accidental push to a public fork/mirror.
- Follow-up cleanup required: resolve `DART API KEY.rtf` (delete it, or add to `.gitignore`) before the next commit — it currently sits in a gap where it's untracked but not excluded.
