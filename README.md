# autotime-sap-clone

A Daily-free macOS time prompt logger and SAP Fiori time-entry helper.

This project replicates the useful parts of the original `skalarproduktraum/autotime` workflow without requiring the Daily app. It gives you:

1. A macOS popup that periodically asks what you are working on.
2. A converter that turns the popup log into a SAP-ready `redistributed_schedule.xlsx` workbook.
3. A Playwright helper that can dry-run or submit clock-in / clock-out entries in SAP Fiori Time Entry.

> Safety note: Always inspect the generated Excel workbook and run SAP with `--dry-run` first. SAP UI selectors can differ between installations.

## What this does and does not do

This does **not** continuously monitor your computer like Daily. Each saved popup entry is treated as one time block. For example, if the popup interval is 30 minutes, every saved entry counts as 30 minutes of work.

Use 15 minutes if you want better accuracy.

## Repository files

| File | Purpose |
|---|---|
| `mac_prompt_logger.py` | Shows the macOS popup and writes `autotime_log.csv` |
| `start_autotime.sh` | Installs/starts the LaunchAgent popup schedule |
| `stop_autotime.sh` | Stops the LaunchAgent |
| `make_schedule_from_log.py` | Converts popup logs into `redistributed_schedule.xlsx` |
| `fill_sap.py` | Uses Playwright/Chromium to fill SAP Fiori Time Entry |
| `pyproject.toml` | Python dependencies for `uv` |

## Install

```bash
brew install uv
cd ~/autotime-sap-clone
uv sync
uv run playwright install chromium
```

## Start the popup logger

Every 30 minutes:

```bash
./start_autotime.sh 30
```

Every 15 minutes:

```bash
./start_autotime.sh 15
```

The log is saved here:

```bash
~/Documents/autotime_sap/autotime_log.csv
```

Open the log:

```bash
open ~/Documents/autotime_sap/autotime_log.csv
```

Stop the popup logger:

```bash
./stop_autotime.sh
```

## Create the SAP workbook

For a month:

```bash
uv run python make_schedule_from_log.py --month 2026-05
```

With vacation/sick/off days:

```bash
uv run python make_schedule_from_log.py --month 2026-05 \
  --off 05.05.2026 \
  --off 20.05.2026-22.05.2026
```

With ignored categories:

```bash
uv run python make_schedule_from_log.py --month 2026-05 \
  -i "personal" -i "lunch" -i "reading"
```

This writes:

```bash
redistributed_schedule.xlsx
```

Open and check it carefully before SAP:

```bash
open redistributed_schedule.xlsx
```

## SAP dry run first

Use the real SAP Time Entry URL from your browser:

```bash
uv run python fill_sap.py \
  --url 'https://YOUR-SAP-HOST/flp#TimeEntry-change' \
  --xlsx redistributed_schedule.xlsx \
  --dry-run \
  --slow 500
```

Log in manually and complete 2FA. The script uses a persistent Chromium profile in `./.sap-profile/`, so your session may be reused until it expires.

## Real SAP submission

Only after the dry run is clean:

```bash
uv run python fill_sap.py \
  --url 'https://YOUR-SAP-HOST/flp#TimeEntry-change' \
  --xlsx redistributed_schedule.xlsx \
  --slow 500
```

## Test one week only

```bash
uv run python fill_sap.py \
  --url 'https://YOUR-SAP-HOST/flp#TimeEntry-change' \
  --xlsx redistributed_schedule.xlsx \
  --from 2026-05-04 \
  --to 2026-05-08 \
  --dry-run \
  --slow 500
```

## Behavior notes

- Weekend rows are skipped.
- Manual off days are skipped.
- Zero weekdays are skipped and not used as redistribution targets.
- Work time above 9 hours is moved to nearby eligible working days with capacity.
- Breaks are added to calculate end time:
  - more than 6 h work: +30 min
  - more than 9 h work: +75 min total
- If a day has no valid start, it defaults to about 09:30.
- SAP selectors may need adjustment for your exact SAP page. Start with `--dry-run --slow 500`.

## Privacy

The generated files can contain work activity and SAP timing data. They are ignored by Git through `.gitignore` and should not be committed.
