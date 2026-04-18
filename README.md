# Habit Tracker

This project generates a spreadsheet-based habit tracker workbook.

The workbook includes:

- An `Overview` sheet with yearly KPIs
- Monthly consistency and check-in charts
- One tab per month
- Space to add habits and track completion by day

## Generate The Workbook

From the project root:

```bash
node build_habit_tracker.mjs --year 2026 --output-dir outputs/2026-tracker
```

If you want to use the bundled runtime that was used in this workspace:

```bash
/Users/alex.rocha/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin/node build_habit_tracker.mjs --year 2026 --output-dir outputs/2026-tracker
```

If you omit the options, the script:

- uses the current calendar year
- creates a timestamped output folder inside `outputs/`

Example:

```bash
node build_habit_tracker.mjs
```

That produces files like:

```text
outputs/20260418-110000/habit-tracker-2026.xlsx
outputs/20260418-110000/previews/
```

## Command Line Options

- `--year <year>` sets the workbook year
- `--output-dir <path>` sets the export folder
- `--help` prints usage information

## How To Use The Tracker

1. Open the generated `habit-tracker-<year>.xlsx` file.
2. Start on the `Overview` tab if you want a yearly summary.
3. Go to a monthly tab such as `January`.
4. Enter each habit name in column `A`, starting at row `8`.
5. For each day you complete a habit, enter `x` in the matching day column.
6. Leave a day blank if the habit was not completed.

## What Updates Automatically

- The KPI area at the top of each month:
  days, active habits, completed check-ins, possible check-ins, and monthly consistency
- The `Monthly Total` and `%` columns on each monthly sheet
- The `Overview` sheet summary table
- The overview charts for:
  consistency by month and completed check-ins by month

## Notes

- Weekend columns are shaded for easier scanning.
- Unused extra day columns in shorter months are disabled with `-`.
- The template starts empty, so the overview shows `0` values until you add habits and begin tracking.
