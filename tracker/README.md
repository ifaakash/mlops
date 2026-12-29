# MLOps Journey Tracker

`tracker.json` is the source of truth. `tracker.pptx` is generated from it, so never edit the deck by hand.

## Update

```bash
cd tracker
npm install          # first time only
# edit tracker.json: change a status, add a task, a retro or a log entry
npm run build        # regenerates tracker.pptx
```

## Editing `tracker.json`

| To... | Do this |
|---|---|
| Start or finish a task | Set `"status"` to `todo`, `doing` or `done`; add `"done_on": "YYYY-MM-DD"` when done |
| Add a task | Append to `phases[].tasks` with a new `id` (e.g. `P1-09`); add `"optional": true` for side quests |
| Move to a new week or phase | Change `meta.currentWeek` / `meta.currentPhase` |
| Log a session | Append `{ "date", "summary" }` to `log`; bump `meta.updated` |
| Run a retro | Append to `retros` (the deck shows the latest one) |

The Kanban, progress counts and phase status are all calculated from the data.

Tracks: `mlops`, `devops`, `k8s`, `linuxnet`, `bite`, `sysdesign`.
