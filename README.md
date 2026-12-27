# MCSR Private Room Tracker

Track completed [MCSR Ranked](https://docs.mcsrranked.com/) private room runs in your own Google Sheet. See seed types, route order, Twitch broadcasts when available, seven cumulative milestones and the time between each pair of milestones.

## Install from scratch

1. Create a **blank Google spreadsheet** on a computer. Open **Extensions → Apps Script**.
2. Open [Tracker.gs for v1.2.0](https://github.com/myerDOT/MCSR-private-room-tracker/blob/v1.2.0/Tracker.gs). Review the file and copy its entire contents into **Code.gs**, replacing the starter function. Save.
3. Select **setupTracker**, click **Run** and review Google's authorization prompt. The script needs access to this spreadsheet and external requests. It creates the tabs and buttons automatically.
4. Reload the sheet. Enter your Minecraft username in **Dashboard C5**. Use the buttons or the **Private Rooms** menu.

Already using a tracker? Follow the [upgrade instructions](docs/updating.md) to keep your history. A copy of an older template still has its original code until you upgrade.

## Log your runs

- **Import Latest** checks only your newest private room match. If you didn't finish, already logged the run or excluded it, the tracker shows why it skipped the match.
- **Catch Up** searches the last N matches, an inclusive date range in the spreadsheet's time zone, or matches since your last confirmed search. The count applies before filtering. For long searches press Catch Up again until the review is complete.
- Choose **Include** or **Exclude** per run, then **Confirm**. **Cancel** keeps the last confirmed checkpoint.
- Choose **Exclude** in Match History to archive a run. Use **Restore** in Exclusions to bring a previously logged run back. Runs excluded before import return to review.

**Splits** uses the earliest recorded event for each milestone. **Segments** follows the actual route, including Fortress-first runs. Missing milestones remain blank. An interval spans the adjacent recorded milestones. Completion comes from the tracked player's finish, even when another player won.

## Privacy and storage

The tracker uses the public MCSR API for usernames, UUIDs, match IDs and history queries. No API key is needed. GitHub checks fetch the same public version file for everyone. They send no spreadsheet contents or player identifiers. Automatic checks are off by default.

Your records live in the hidden **_Runs** sheet. **Timeline** retains original player events. The other data tabs are regenerated from saved records. Keep custom analyses on separate tabs and leave tracker headers and tab names intact. Hidden tabs remain accessible to people who copy the file. Share a fresh blank installation instead of a personal tracker.

## Development

The single Apps Script file is the installable source. Run the offline suite from the repository root with Node.js 20 or later.

```sh
node --check < Tracker.gs
node tests/test.cjs
```

Tests use synthetic matches and simulated Google services. Verify the menu, authorization, button placement, an actual import and update checks on a disposable Google Sheet before distributing a modified template.

[Release history](CHANGELOG.md) · [Updating and publishing](docs/updating.md)

## Statistics

Bastion performance measures the time from Bastion entry to Fortress entry, grouped by bastion type. Both entries must be present in that order. The Overworld summary and pairing heatmap still measure full completion times. Yellow cells have fewer runs than the minimum in C77. A dash marks missing results. Missing seed classifications count as Custom.

The split table uses only complete routes. **Average eligible finish** is the mean completion of those runs. Each **Share of whole run** divides the average segment by that mean. Checking C58 combines Fortress and Blind and restricts the split sample to Bastion-first routes. Other statistics stay independent of that control.
