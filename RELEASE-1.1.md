# Release 1.1

24 December 2026

## New

- **Send to multiple subscriptions:** import an Excel file of Customer ID and Subscription ID, tick the rows you want, and send every selected usage to each of them. Includes a file template, a results tab and Excel export.
- **Optional database check:** turn off **Verify results in the database** to simulate without database settings. Accepted CDRs are then marked **Sent** instead of **Success**.
- **Stop button:** ends a running simulation and keeps the results so far. Remaining CDRs are marked **Not sent**; a request cut off before a response is marked **Unknown**.
- **Reload button:** reads the usage or subscription file again after you edit and save it in Excel. Ticks are kept.

## Changed

- The **IDs by cURL type** box is hidden while sending to ticked subscriptions, because the IDs come from the file.
- Import, Reload, Prepare and Simulate are disabled while a simulation is running.

## Fixed

- A cURL that never responds no longer blocks the rest of the run. It fails after 45 seconds.
- Large exports no longer fail on Excel's cell size limit.
- Closing the window now stops sending.

## Notes

- Simulating again resends everything selected, so untick CDRs that were already sent.
- Exported results contain the access key in the Request column.
