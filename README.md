# HR Management System — Excel + VBA

An Excel-based HR system for a hospital security department. Employee status, violations and leave requests are all entered through forms. The data sheets are locked, every change is written to an audit log, and a live dashboard updates on each save.

> Client project (healthcare sector, Saudi Arabia). Published with **sample data only**: names, phones and e-mails are fictitious.

![Dashboard](screenshots/01-dashboard.png)

**Demo video (95 s):** [demo/hr-system-demo.mp4](demo/hr-system-demo.mp4). It walks through search, add, edit and delete, the validation rules, the dashboard year filter, sheet protection and the audit log.

## The solution

One `.xlsm` workbook with a main menu and three data-entry forms. Users never type into the tables directly.

| Area | What it does |
| --- | --- |
| **Main menu** | One-click navigation to every form, the dashboard, the employee database and the settings lists. Exit asks for confirmation, then saves. |
| **Employee Status form** | Search by ID or partial name (it warns when several employees match). Adds a new status row to keep a full history. Edit and delete act on the latest record, with confirmation. |
| **Violations form** | Logs violations (type, location, date, signed or not) with an auto-numbered ID. Edit and delete come with confirmation. |
| **Leaves form** | Logs leave requests (type, date, days, approved or rejected). Duplicates are blocked: same employee, date and type. |
| **Business rules** | Inactive or terminated employees are view-only. A new status date must be later than the last one. Days must be a positive number. A leave can't be both approved and rejected. |
| **Protection** | The data sheets are locked. Forms write through VBA (`UserInterfaceOnly`). Filtering and sorting still work. |
| **Audit log** | Every add, edit and delete is logged with time, Windows user, action, table, record ID and details. New rows are stamped with `CreatedBy`. |
| **Dashboard** | 4 KPI cards and 4 charts: approved leave days by month, employee status, violations by type, and leave requests by status. A year filter drives everything. |

### How the dashboard stays live

It uses no PivotTables, so there is nothing to refresh. A hidden calculation sheet (`DashCalc`) holds `COUNTIFS` / `SUMIFS` formulas over the structured tables (`Tbl_Main`, `Tbl_Leaves`, `Tbl_Violations`), filtered by the named cell `DashYear`. Charts read those ranges, and KPI cards are shapes linked to cells. Any change made through a form updates the dashboard immediately.

```
=SUMIFS(Tbl_Leaves[DailyCount], Tbl_Leaves[LeaveStatus], "Approved",
        Tbl_Leaves[LeaveDate], ">=" & DATE(DashYear, 1, 1),
        Tbl_Leaves[LeaveDate], "<"  & DATE(DashYear, 2, 1))
```

## Screenshots

| | |
| --- | --- |
| ![Main menu](screenshots/02-main-menu.png) Main menu | ![Employee status](screenshots/03-employee-status-form.png) Employee status form, loaded by partial-name search |
| ![Violations](screenshots/04-violations-form.png) Violations form | ![Duplicate leave](screenshots/05-duplicate-leave-blocked.png) Duplicate leave blocked |
| ![Edit confirmation](screenshots/06-edit-confirmation.png) Every edit and delete asks for confirmation | ![Employees database](screenshots/07-employees-database.png) Employee database (view only) |
| ![Protected sheet](screenshots/08-protected-sheet.png) Direct typing into a data sheet is blocked | ![Audit log](screenshots/09-audit-log.png) Audit log of every change |

## Tools

Excel (structured tables, named ranges, data validation, charts), VBA (UserForms, modules, workbook events, sheet protection).

## Repository contents

```
HR_System.xlsm               the workbook, sample data loaded
src/modules/                 Module1 (form launchers), modCore (search, IDs, audit, protection), modDashboard, modNav, modSetup
src/forms/                   code-behind of the three forms
src/workbook/ThisWorkbook.vba
sample-data/HR_SampleData.xlsx   15 fictitious employees with status, violation and leave records
screenshots/
demo/hr-system-demo.mp4
```

The `src/` files are text exports of the VBA project, so the code can be read on GitHub without opening Excel.

## Run it

1. Download `HR_System.xlsm`. Right-click it, open Properties, tick **Unblock**, then click OK.
2. Open it in Excel for Windows (2016 or later) and click **Enable Content**.
3. The main menu opens. The demo sheet password is `1234`; it is set in `modCore.APP_PASSWORD`.
