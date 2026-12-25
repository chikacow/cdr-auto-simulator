# Mercury CDR Simulator (JavaFX)

Desktop application for preparing and sending Mercury CDR cURLs from Excel.

## Run the application

Java 17 and Maven are required.

```bash
cd /Users/kiencc/Downloads/cdr-simulator-fx
mvn javafx:run
```

On macOS, you can start `run-cdr-simulator.command` after granting execute permission once:

```bash
chmod +x /Users/kiencc/Downloads/cdr-simulator-fx/run-cdr-simulator.command
/Users/kiencc/Downloads/cdr-simulator-fx/run-cdr-simulator.command
```

On Windows, install Java 17+ and Apache Maven, then double-click `run-cdr-simulator.bat`, or run this from Command Prompt in the project directory:

```bat
run-cdr-simulator.bat
```

On Windows, the application uses Git Bash when available. It writes each cURL to a temporary `.sh` file before running it, preserving the quoted JSON body. Without Git Bash, it parses the cURL and calls `curl.exe` directly.

Do not open `target/cdr-simulator-fx-1.0.0.jar` directly or run `java -jar ...`. That jar does not package the JavaFX native runtime and will report `JavaFX runtime components are missing`.

## Download a packaged desktop app

The **Package desktop applications** GitHub Actions workflow creates self-contained ZIP files for Windows x64, macOS Intel, and macOS Apple Silicon. The ZIP includes Java and JavaFX, so end users only unzip it and open the application; they do not need Java, Maven, Git, or a terminal.

To create packages, open the repository's **Actions** tab, select **Package desktop applications**, and choose **Run workflow**. Download the matching artifact after the workflow finishes. On the first launch of an unsigned macOS package, use Control-click, then choose **Open**.

## Run and debug in IntelliJ

The bundled **Run Mercury CDR Simulator** Application configuration is for macOS Apple Silicon. On Windows, run the Maven goal `javafx:run` from IntelliJ's Maven panel, or use `run-cdr-simulator.bat`.

## Input Excel file

- Standard format: the worksheet starts with `Usage` and `Curl`.
- Optional columns are `Note`, `Data Usage`, `Unit`, `Expected iNew`, and `Expected AAX`.
- `Expected iNew` is compared with `aax2.c_cdr_inew_raw.charged_quantity`.
- `Expected AAX` is compared with `aax2.d_cdrs.amount` for client `1130`.
- After selecting an Excel file, choose the worksheet to import. Other worksheets are not changed or read.

Rows with a Usage but no Curl stay visible as `Missing cURL`, but cannot be selected, prepared, or simulated.

Each cURL must contain `/charge/offline/data`, `/charge/offline/session`, or `/charge/offline/event`; an `accessKey` header; and the JSON fields `sessionBeginTimeStamp`, `startTime`, and `sessionId`.

### Edit the Excel file and reload

Edit the imported file in Excel, save it, then click **Reload** in the simulator; there is no need to import it again. The Usage file and the subscription file each have their own **Reload** button (the second one is in the **Subscriptions** tab).

- Ticks are kept for rows that are still in the file. New Usages start ticked and new subscriptions start unticked, as on import.
- Reloading the Usage file clears the results shown in the **Usages** tab, so export them first if you need them.
- If the file cannot be read or has invalid rows, the data already in the tool stays unchanged.
- Reload and import are not available while a simulation is running.

## Database verification (optional)

**Verify results in the database** is on by default. Clear it to simulate without any database settings. A CDR whose response contains `"responseDetail": "OK"` is then marked **Sent** in blue instead of **Success**, because nothing confirmed that its records were created; any other response is **Failed**. The exported SQL can still be used to check manually. The choice is not saved when the application closes.

When verification is on, before simulating, expand **Database verification (read-only)** and configure PostgreSQL Host, Port, Database, Schema, Username, and Password. Click its title again, or press `Esc` while in a database field, to collapse it. The application keeps these values only in memory.

The application only executes fixed, parameterized `SELECT` statements. It never sends `INSERT`, `UPDATE`, `DELETE`, DDL, or user-entered SQL. Use a database account that has `SELECT` permissions only.

After a cURL returns `"responseDetail": "OK"`, the tool waits up to 30 seconds for the database records. A CDR is successful only when all checks pass:

1. A `c_cdr_inew_raw` row exists for its Session ID.
2. Its `charged_quantity` equals `Expected iNew` when that value is supplied.
3. Exactly two `d_cdrs` rows reference that iNew raw ID: one for the configured client (or one non-`1130` client if Client ID is blank) and one for client `1130`.
4. The client `1130` `amount` equals `Expected AAX` when that value is supplied.

## Workflow

1. Import the Excel file. Client ID is optional: enter it to check that exact client alongside `1130`; leave it blank to check for any non-`1130` client alongside `1130`.
2. Customer ID, Subscription ID, and Access key are optional. Leave a field blank to keep the value already present in each individual cURL; enter a value to override it for that CDR type. Notes are displayed next to Usage and included in exported results.
3. Every Usage is selected for **Use tool config** by default. Clear that checkbox for a specific Usage to preserve its original Customer ID, Subscription ID, and Access key, even when tool configuration is entered.
4. Choose a Session ID mode: **Auto generate** (default), **Use exact Session ID**, or **Auto generate with prefix**. An exact Session ID may be shared by multiple Usage rows.
5. Select **Prepare cURL and SQL** to create configured cURLs and a Session ID for each CDR.
6. Select the required rows and click **Simulate selected**. The application asks for confirmation before sending requests.
7. A response containing `"responseDetail": "OK"` proceeds to database verification, when it is on. It is marked **Success** in green only after every database check passes; every rejection or mismatch is **Failed** in red.
8. Click **Export Excel results**. The `CDR Results` sheet provides one SQL query per CDR. The `Batch Check` sheet provides one query for all generated CDRs. It returns only exceptions: no CDR created, required client missing, or client `1130` missing.

### Stop a running simulation

Click **Stop** to end the run. No further CDRs are sent, and the CDR in progress gets up to 5 seconds to finish. CDRs already sent cannot be recalled. Results so far stay on screen and can be exported:

- **Not sent**: the CDR was never sent. It is left out of the `Batch Check` query.
- **Unknown**: the request was cut off before a response arrived, so the server may or may not have received it. Check it with its SQL.
- **Sent**: the server accepted the CDR, but its database check was stopped.

Simulating again starts from the beginning, so untick what was already sent to avoid sending it twice. Closing the application window also stops the run.

### Send to multiple subscriptions (optional)

1. Import the Usage file as usual and select the Usage rows to send.
2. Open the **Subscriptions** tab and click **Create subscription template**. Fill in **Customer ID** and **Subscription ID**, one subscription per row.
3. Click **Import subscriptions**, then tick the subscriptions to send to. Importing turns on **Send to the ticked subscriptions**; clear it to return to the normal single-subscription flow.
4. Click **Simulate selected**. Every selected Usage is sent once to every ticked subscription, one at a time, and the confirmation shows the total. Customer ID and Subscription ID always come from the file in this mode, so the **IDs by cURL type** box is hidden; the Access key still follows the configuration above.
5. See the outcome in **Results by subscription**, and click **Export Excel results** to save it. The export has the usual columns plus Customer ID and Subscription ID.

Each CDR gets its own Session ID, so **Use exact Session ID** is not available in this mode. Duplicate rows are skipped, and a file with a missing or invalid ID is not imported until it is fixed. For large runs, the `Batch Check` sheet contains several queries, one per row.

Every Prepare or Simulate action starts a new run. It clears the prior Status, Result, Request, Response, Session ID, and SQL checks for all Usage rows before generating new values for the rows that are processed.

Timestamps use UTC in `yyyy-MM-dd'T'HH:mm:ss.SSSZ` format, for example `2026-09-23T09:21:49.622Z`. The Access key is only kept in memory while the application runs.
# cdr-auto-simulator
