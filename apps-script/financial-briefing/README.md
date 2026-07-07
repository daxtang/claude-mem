# Autonomous Monthly Financial Briefing (Google Apps Script)

A headless, scheduled system bound to your Finances spreadsheet. It reads your
financial tabs, calls the Anthropic API, and emails you a monthly briefing —
plus a daily tripwire scan that stays silent unless something genuinely needs
you before the 1st.

- **Writes only** to its own hidden `Briefing_State` tab and the `Active`
  column of `Briefing_Config`. Never touches your financial data.
- **Recommends, never executes.** No trades, transfers, or money movement.
- **Model tiering:** `claude-opus-4-8` for the monthly briefing,
  `claude-haiku-4-5` for the cheap daily scan.
- API key lives in Script Properties, never in code.

## Install (one time, ~10 minutes)

1. **Open the script editor from the spreadsheet.** In your Finances
   spreadsheet: `Extensions → Apps Script`. (Container-bound scripts don't
   need the spreadsheet ID — the script always operates on the sheet it's
   bound to, so opening the editor *from the right spreadsheet* is the ID
   confirmation.)
2. **Paste the code.** Replace the default `Code.gs` contents with the
   contents of `Code.gs` from this folder. Save.
3. **Set Script Properties.** Gear icon (`Project Settings`) → `Script
   Properties` → add:
   - `ANTHROPIC_API_KEY` = your Anthropic API key
   - `RECIPIENT_EMAIL` = `davebuysthings@gmail.com` (optional — defaults to
     the Google account running the script)
4. **Run `setupBriefingConfig`** from the function dropdown → Run. Approve the
   authorization prompts (Sheets + email + external requests). This creates:
   - `Briefing_Config` — Targets table (seeded: Down payment $200k / Y,
     Contribution true-up $1,689/mo / Y, Discretionary ceiling / N) and a
     Current Focus dropdown (Auto / Down payment / Retirement / Debt paydown,
     default Auto).
   - `Briefing_State` (hidden) — prior-cycle snapshot, timestamps, and the
     seeded open-loop queue (down-payment source, CPA consult, Yifei
     alignment, credit pull, portfolio cleanup, ACATS, true-up). Unhide it
     (`View → Hidden sheets`) to edit items, mark one `done`, or set a
     **Snooze Until** date — a snoozed item goes silent until that date
     instead of re-nagging monthly.
5. **Run `inspectSchema`** — emails you a dump of every tab's headers and row
   counts. Skim it once: if a tab named in the script (`Monthly Dashboard`,
   `Budget Calculator`, `Payroll`, `Net_Worth`, `Balance History`,
   `N_Transactions`) doesn't match your actual tab names, fix the name in the
   `CONFIG.DATA_TABS` list at the top of the script. All column reading is
   header-driven — no column positions are assumed anywhere.

## Dry run (do this before any triggers exist)

- Run **`dryRunMonthly`** — generates the full three-module briefing from your
  real data and emails it to you with a `[DRY RUN]` subject. It does **not**
  write state, deactivate targets, or install anything, so you can run it as
  many times as you like while editing the open-loop queue or config.
- Run **`dryRunScan`** — runs the interrupt tripwire once; in dry-run mode it
  emails you the verdict even when quiet, so you can see what the scanner saw.

Iterate: edit `Briefing_State` open loops / `Briefing_Config`, re-run
`dryRunMonthly`, until the output earns the open.

## Go live (only after you approve the dry run)

Run **`installTriggers`**. This installs exactly two time-driven triggers:

| Trigger | Schedule | Behavior |
|---|---|---|
| `monthlyBriefingTrigger` | 1st of each month, ~7am | Always emails (a run failure emails a short failure notice instead of failing silently) |
| `interruptScanTrigger` | Daily ~8am (skips the 1st) | Silent unless a high-bar tripwire fires; never sends an empty interrupt; same reason won't re-fire within 7 days |

`removeTriggers` uninstalls both.

## How it behaves

- **Module 1 — What needs you:** the open-loop queue from `Briefing_State`,
  with blocking reason and days open. Snoozed/done items are excluded before
  the model ever sees them. "Nothing is actionable" is stated plainly.
- **Module 2 — What changed:** deltas only, diffed against the prior-cycle
  snapshot stored in `Briefing_State`. First run is a baseline month (short
  orientation instead of a diff).
- **Module 3 — Where you stand:** one metric, driven by Current Focus
  (Auto → net-worth trajectory + savings rate). The config is always echoed
  ("Focus: down payment, target $200k, set 2026-06-15") so stale steering is
  visible.
- **Staleness guard:** if the latest Balance History date is >14 days old, the
  briefing flags "Data last synced N days ago — figures may be incomplete."
- **Auto-deactivate:** a target past its Deadline is set Active=N by the
  script; a target whose Value the data clearly shows as met is deactivated
  via a model marker, with a note that focus reverts to Auto unless reset.

## Cost (rough)

Monthly briefing: one Opus 4.8 call/month (~20–60k input tokens depending on
sheet size, ~1k output) — on the order of $0.20–$0.70/month. Daily scan: one
Haiku 4.5 call/day (~$0.02–$0.05/day). Total well under a few dollars a month.

## Later (deliberately not built in v1)

- Rate/market tracking beyond an optional footer line.
- Transaction categorization (Tiller owns this).
- Scenario modeling / affordability re-runs (the briefing only flags *when*
  one is worth re-running in a chat session).
- A snooze UI (edit the hidden tab directly for now).
- Value-met detection via a user-designated "measuring column" in
  Briefing_Config instead of model judgment.
