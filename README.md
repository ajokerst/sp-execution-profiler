# SP Execution Profiler

A Windows desktop tool that runs a stored procedure in Azure SQL Database with STATISTICS PROFILE, IO and TIME turned on, and shows the plan rows, live progress, waits, reads and messages in one window. It is for developers and data engineers who tune stored procedures and want to compare one run with the next.

**The procedure really runs.** Anything it inserts, updates, deletes or sends outside the database happens, unless rollback mode undoes it, and rollback mode has limits (see [Safety notes](#safety-notes)). Try it against a development or test database first.

![Plan rows of a sample procedure, with a misestimate, a sort warning and a key lookup highlighted](docs/screenshots/results.png)

![Cost per statement, and estimated against actual rows](docs/screenshots/cost.png)

*Sample data.*

## Requirements

- Windows with Windows PowerShell 5.1 (`powershell.exe`). The charts use .NET Framework WinForms charting, which PowerShell 7 does not have.
- The PowerShell modules `Az.Accounts` and `Az.Sql`.
- An Azure SQL Database (the Azure service) in the public Azure cloud, reachable on TCP port 1433 from your PC.
- A Microsoft Entra ID account with the permissions listed below. SQL logins (user name and password) are not supported.
- A screen large enough for the window: its minimum size is 1400 x 900.

It does not connect to SQL Server installed on your own servers, to Azure SQL Managed Instance, or to Synapse.

## Permissions needed

| Where | Permission | Why |
|---|---|---|
| Azure | Reader on the subscription, or on the SQL server resources | List subscriptions, servers and databases |
| Azure SQL server | Firewall rule (or private network access) for your PC | Connect |
| Database | A user for your Entra account or group | Connect |
| Database | `EXECUTE` on the procedure | Run it |
| Database | `SHOWPLAN` | STATISTICS PROFILE and STATISTICS XML |
| Database | `VIEW DATABASE STATE` (or `VIEW DATABASE PERFORMANCE STATE`) | Live progress, live plan, run totals and wait stats |
| Database | `KILL DATABASE CONNECTION` (optional) | The fallback KILL if Stop's cancel is not enough |

The procedure also needs whatever rights its own statements need. An administrator can grant the database permissions like this:

```sql
CREATE USER [someone@contoso.com] FROM EXTERNAL PROVIDER;
GRANT EXECUTE TO [someone@contoso.com];
GRANT SHOWPLAN TO [someone@contoso.com];
GRANT VIEW DATABASE STATE TO [someone@contoso.com];
```

`GRANT EXECUTE TO` covers every procedure in the database. To limit it, use `GRANT EXECUTE ON OBJECT::dbo.MyProcedure TO [someone@contoso.com];`.

## Install

1. Open this repository's page, click **Code**, then **Download ZIP**.
2. In File Explorer, right-click the downloaded ZIP, click **Extract All...**, choose a folder, and click **Extract**.
3. Click **Start**, type `Windows PowerShell`, and click **Windows PowerShell** (not "PowerShell 7").
4. Install the two modules. Type this and press Enter:
   ```powershell
   Install-Module Az.Accounts, Az.Sql -Scope CurrentUser
   ```
5. If asked to install the NuGet provider, type `Y` and press Enter. If asked about an untrusted repository, type `A` and press Enter.
6. Go to the extracted folder (change the path to yours):
   ```powershell
   cd C:\Tools\sp-execution-profiler
   ```
7. Remove the "downloaded from the internet" mark, after you have looked over the script:
   ```powershell
   Unblock-File .\SP-ExecutionProfiler.ps1, .\tests\SP-ExecutionProfiler.SmokeTest.ps1
   ```

## Start it

In Windows PowerShell, in the tool's folder, type one of these and press Enter:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\SP-ExecutionProfiler.ps1
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\SP-ExecutionProfiler.ps1 -TenantId contoso.onmicrosoft.com
```

Leave the console window open while you use the tool.

| Parameter | Required | Default | Meaning |
|---|---|---|---|
| `-TenantId` | No | empty | Microsoft Entra tenant ID or domain. Empty means your account's default tenant. Use it if you are a guest in the tenant that holds the database. |

## Use it

### Choose the procedure

The left side has numbered steps.

1. **Step 1 - Login:** click **Sign in to Azure** and complete the sign-in window or browser page. The button turns green and shows your account. If the console window asks you to pick a tenant and subscription, click that window and press Enter.
2. **Step 2 - Subscription:** open the list and click your subscription.
3. **Step 3 - Azure SQL Server:** open the list and click your server.
4. **Step 4 - Database:** open the list and click your database.
5. **Step 5 - Stored Procedure:** open the list and click the procedure. To narrow the list, type part of the name in **Filter**.

Each list shows its first item already selected, and clicking that same item again does not load the next step. If the one you want is already shown, click the round-arrow reload button on the **next** step instead. For example, if your subscription is already shown in Step 2, click the reload button in Step 3.

### Enter parameters

In **Step 6 - Run Profile**, click a cell in the **Value** column and type.

| What you type | What is sent |
|---|---|
| nothing | The parameter is left out, so the procedure's default applies |
| `NULL` | NULL |
| `'NULL'` | The text NULL |
| `''` | An empty string |
| `'  abc  '` | The text with its spaces (unquoted values are trimmed) |
| `0x0A1B` | Binary, for `binary`, `varbinary`, `image` and `rowversion` |
| anything else | The text as typed, converted by SQL Server to the parameter's type |

- Do not put quotes around ordinary values. `'abc'` and `abc` send the same thing.
- Dates are safest as `2026-01-31` or `2026-01-31T13:45:00`.
- OUTPUT parameters are always passed. A blank OUTPUT cell sends NULL, not the default.
- Table-valued parameters cannot be entered. The procedure's default, if any, is used.
- Values are sent as query parameters, not pasted into the SQL text.

To keep a set of values, click **Save...**, type a name and click **OK**. Pick it later in **Saved sets**. **Delete** removes the selected set. The values from your last run are saved automatically as **(last run)** and filled in when you choose that procedure again.

### Set the two options

- **Rollback mode (BEGIN TRAN ... ROLLBACK):** off by default. Tick it to run inside a transaction that is rolled back afterwards. Read [Safety notes](#safety-notes) first.
- **Capture final actual plan (SET STATISTICS XML):** on by default. It returns a plan for each statement executed (the first 250 are kept). Untick it for procedures with long loops.

### Run and stop

1. Click **Run Profile**, or press **F5**.
2. Watch the progress bar. It shows how far down the procedure text the current statement is, not how much time is left. A moving bar means the position is not known yet.
3. To stop, click **Stop**, or press **Esc** and click **Yes**. The tool cancels the query, cancels again after 3 seconds, and after 8 seconds sends `KILL` for the session if it can confirm the session is still this run's.

### Read the results

| Tab | What it shows |
|---|---|
| Merged Results | One row per plan operator per statement execution. **Flags** marks large row estimate errors, warnings, lookups, sorts and large scans. |
| Live Execution | The running statement and a sample about every 2 seconds: status, waits, blocking, CPU, reads, writes. |
| Plan XML | The live plan while running, then the actual plan. **Refresh Live Plan** asks for a new one. **View Graphical Plan** opens it in your browser. |
| Cost Analysis | Cost and row charts by statement, and a text summary. |
| Waits & IO | Session wait stats, reads by table, run totals, output values and result set row counts. |
| Messages | PRINT output and STATISTICS IO/TIME messages. |
| History | Earlier runs. |
| Export | Save or copy the results. |

The procedure's own result sets are counted but not shown.

The **Execution Log** at the top right has a search box with **Find Next**, plus **Save...** and **Clear**. **Dark mode** is at the top right of the window.

### Compare runs

1. Open the **History** tab. With **This procedure only** ticked, you see runs for the selected server, database and procedure. Untick it to see all.
2. Click the first run, then hold **Ctrl** and click the second.
3. Click **Compare Selected (2)**. Run A is the older one. Green means Run B is lower, red means higher.
4. Click **Copy** to put the table on the clipboard.

**Open Folder** opens the history folder. **Delete Selected** deletes the chosen runs after you confirm.

### Export

On the **Export** tab:

| Button | Result |
|---|---|
| Export TSV, Export CSV | The Merged Results table |
| Copy to Clipboard | The same table, tab separated |
| Export SQL Plan | A `.sqlplan` file you can open in SQL Server Management Studio |
| Open Last SQL Plan | Opens that file in whatever program is set for `.sqlplan` |
| View Graphical Plan | Opens the plan in your browser |
| Export Charts PNG, Export Charts JPEG | One image per chart |
| Export Diagnostic Bundle | A ZIP with the run summary, live samples, plan rows, cost summary, IO, waits, messages, the history record and plans |

## Safety notes

### What it does to the database

It runs the procedure you choose, reads catalog views and dynamic management views, and may send `KILL` for its own run when you press Stop. It does not create or change database objects itself.

### Rollback mode is not a sandbox

- If the procedure runs its own `COMMIT` without a matching `BEGIN TRANSACTION`, or runs `ROLLBACK` and carries on, changes can become **permanent**. When the tool can tell this happened, it says **NOT fully rolled back**.
- If the run fails or you stop it, the tool says **rollback not verified**. A transaction that is still open is rolled back when the connection closes, but anything the procedure had already committed stays.
- Identity and sequence values are used up, and effects outside the database (messages, external calls) are not undone.
- Locks are held until the run ends, so other users can be blocked.

### What is saved on your PC

Nothing is encrypted, and nothing is deleted automatically. Parameter values, output values, statement text and error messages can contain sensitive data.

| Location | Contents |
|---|---|
| `%APPDATA%\SPProfiler\paramsets.json` | Parameter values in plain text for every saved set, including **(last run)**, written each time you click Run. Also server, database and procedure names. |
| `%APPDATA%\SPProfiler\history\*.json` | One file per run: server, database, procedure, parameter values, output values, the first 200 characters of each statement, IO, waits and totals. |
| `%APPDATA%\SPProfiler\theme.txt` | `light` or `dark` |
| `%TEMP%\SPProfilerDiag_<start time>\session.log` | The execution log, including the `EXEC` line with parameter values and your account name |
| Same folder, `transcript.txt` | PowerShell transcript of the console |
| Same folder, `messages_*.txt` | All PRINT and STATISTICS messages of each run |
| Same folder, `plan_*.html`, `LivePlan-*.sqlplan` | Plans you opened. Plans contain statement text and can contain parameter values. |

To remove everything, close the tool, press **Win+R**, open `%APPDATA%` and delete the `SPProfiler` folder, then open `%TEMP%` and delete the `SPProfilerDiag_*` folders. Files you exported stay where you saved them.

Access tokens are held in memory and are not written to these files by the tool.

### Sharing a diagnostic bundle

The ZIP contains subscription, server, database and procedure names, parameter and output values, statement text, messages and plans. Open it and check every file before you send it to anyone or paste it into an online service.

### Graphical plan viewer

The page it creates contains your plan and loads the open source `html-query-plan` 2.6.1 script and style sheet from `cdn.jsdelivr.net` in your browser. If you do not want third-party script on a page holding your plan, use **Export SQL Plan** and open the file in SQL Server Management Studio.

## Known limitations

- Azure SQL Database only, public Azure cloud only, Microsoft Entra sign-in only.
- Live progress follows the text of the chosen procedure. Inside nested procedures or dynamic SQL the bar holds its last position.
- A run can last at most 12 hours.
- STATISTICS collection adds overhead, so timings are higher than a normal run.
- After an error message from the server, later results in the same run are not read, so totals, waits and output values can be missing.
- The Messages tab trims old text past about 2 million characters. The messages file keeps all of it.
- The Live Execution grid keeps the latest 500 samples.
- Closing the window during a run cancels it but does not add a history record.

## Troubleshooting

| Problem | What to do |
|---|---|
| "Error importing required modules" | Run the `Install-Module` command under Install, in Windows PowerShell. |
| Script is blocked from running | Use the `-ExecutionPolicy Bypass` command under Start it. Your organisation's policy may still forbid it. |
| The window says nothing is happening after Sign in | Look at the console window for a prompt, and check for a sign-in window behind other windows. |
| No subscriptions or servers | Check your Azure Reader role. If you are a guest, start with `-TenantId`. |
| "Failed to load stored procedures" | Check the server firewall rule and that your account is a user in the database. |
| SHOWPLAN permission error | Grant `SHOWPLAN`. |
| "live stats stalled" or no live rows | Grant `VIEW DATABASE STATE`. |
| "KILL failed" | Ask an administrator to run `KILL <session id>` if the query is still running. |
| Run is greyed out | Choose a server, database and procedure. If parameters failed to load, click the reload button in Step 5. |
| Run fails with an error mentioning STATISTICS | Untick **Capture final actual plan** and run again. |

## Tests

`tests\SP-ExecutionProfiler.SmokeTest.ps1` loads the script, builds the window and exercises it with made-up data and a server name that does not exist, so it needs no database. It does need Windows PowerShell 5.1 and a desktop session, and it types into a Save dialog, so leave the keyboard and mouse alone while it runs.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\SP-ExecutionProfiler.SmokeTest.ps1
```

Results are written to `tests\SP-ExecutionProfiler.SmokeTest.Results.txt`. It loads your saved theme setting and creates the usual folders, but saves test history and parameter values to a temporary folder.

`tests/Test-WithSqlServer.ps1` profiles procedures on a real SQL Server and checks rollback mode, live progress, Stop and Kill. It creates and drops a database named `ProfilerTest`, so only use a throwaway server. Both tests run on GitHub after every push. Signing in to Azure and running against Azure SQL have not been tested.

## License

MIT. See [LICENSE](LICENSE).
