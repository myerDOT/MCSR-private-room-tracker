# Updating the tracker

## Check the installed version

In v1.1.0 or later, choose **Private Rooms → Check for updates**. The Updates tab compares the installed version with [version.json](https://github.com/myerDOT/MCSR-private-room-tracker/blob/main/version.json) and shows release notes and a link to the tagged script. GitHub may cache recent changes briefly.

For automatic checks, set **Updates C6** to **On**. The first Import Latest or Catch Up action after a 24-hour interval checks GitHub. You can also check manually at any time. No background trigger is installed. No remotely fetched code is executed.

## Upgrade from v1.0 or later

1. Confirm or cancel any pending Catch Up review. Make a backup with **File → Make a copy**. Keep the current script and note the number of logged and excluded runs.
2. Read the [changelog](../CHANGELOG.md). For the first upgrade from v1.0, use [Tracker.gs v1.2.0](https://github.com/myerDOT/MCSR-private-room-tracker/blob/v1.2.0/Tracker.gs). Later releases appear on the Updates tab.
3. In your **existing** spreadsheet, open **Extensions → Apps Script**. Replace the contents of the original Code.gs with the complete reviewed file. Keep just one copy of the tracker code in the project. Save and run **setupTracker**. Use **Private Rooms → Refresh views** to apply the new display rules to existing matches.
4. Reload the spreadsheet. Check Dashboard C5, the installed version, Match History and Exclusions. Test **Private Rooms → Check for updates**. Keep your backup until verification is complete.

The v1.2.0 installer replaces the v1.0 Updates instructions with GitHub controls. It leaves the old Setup tab in place as a historical copy. Use the tagged GitHub file for future installations. Setup does not rewrite stored matches, edit your player name, or reset the saved catch-up point. The **Install buttons** command reruns setup.

If installation fails, stop importing. Restore the prior script from your backup in the original project. Check the saved records before resuming. If a later release changes the storage format, follow that release's migration and rollback instructions.

## Publish a release

1. Test the upgrade on a disposable copy with both active and excluded runs. Test a new blank installation as well.
2. Set VERSION in Tracker.gs and version in version.json to the same numeric major.minor.patch value. Keep the project identifier unchanged. Update notes, changelog and installation links.
3. Run the offline tests. Check that only source, synthetic tests and documentation are staged.
4. Commit and create an annotated tag named v followed by the version. Push the tag and main together using an atomic push. Keep published tags immutable.
5. Verify that the raw version file on main and the tagged Tracker.gs are accessible without signing in. Test the check from a previous version. Update any separately distributed Google Sheets template by installing the new script in that blank template.
