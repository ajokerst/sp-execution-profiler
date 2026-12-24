# Changelog

## 1.0.2 - 2026-12-24

- Times over an hour no longer show one hour too many (1 h 30 min appeared as 02:30:00).
- Added a test that profiles procedures on a real SQL Server.

## 1.0.1 - 2026-12-23

- Run Profile and Stop are readable while they are turned off.
- The window opens inside the screen, above the taskbar.

## 1.0.0 - 2026-12-23

First public version.

- Optional `-TenantId` parameter. Without it, sign-in uses your account's default tenant.
- Neutral grey colour scheme in light and dark mode. Run stays green and Stop stays red.

Fixes:

- Rollback mode no longer reports "rolled back" without checking. If the procedure runs its own COMMIT or ROLLBACK, you now get a warning that changes may be permanent, and the history records it.
- If loading a procedure's parameters failed, the previous procedure's parameters stayed in the grid and Run stayed enabled. The grid is now emptied and Run is turned off.
- Pressing F5 while still typing in a value cell could run with the old value. The cell is now committed first.
- With two subscriptions of the same name, the first one was always used.
- Binary OUTPUT values showed as `System.Byte[]`. They now show as `0x...`.
- `rowversion`/`timestamp` and `sql_variant` input parameters are now sent in a form SQL Server can convert.
- An unreadable saved-parameter file was overwritten on the next save. It is now kept under a new name.
- Two procedures whose names look the same because they contain dots can now both be selected.
- Pressing Stop after a run had already finished no longer changes the status text.
- The permission check before KILL now names the current database.
- The sign-in background session and the run comparison window are now released after use.
- The Export tab now warns that the diagnostic bundle contains names, parameter values and statement text.
