# Agency Management Tracker

A management system for video editing agencies, built with Google Sheets and Google Apps Script. It connects five spreadsheets so an agency can manage its clients, personnel, tasks and finances in one place.

> **Under development.** The validation system and Financial Management are unfinished, and some synchronization functions currently fail. See [Project Status](#project-status) and [Known Limitations](#known-limitations). It is not ready for real business data.

## Background

I built this while I was a co-owner and one of the managers of a video editing agency, where I also handled payroll and financial distribution. I wanted to replace tools like Monday.com and ClickUp with something made for how an agency works.

I designed and built it on my own. Development paused in November 2026 because of university work and my other projects.

## Features

- Add clients and personnel through custom forms
- Change client details, rates and revision expenses
- Create a tracker tab automatically for each client and for contractual or probationary employees
- Enter tasks in one sheet and send them to the right client tabs
- Keep a dated history of statuses, rates, links, employment and other details
- Archive or delete a client while keeping its tasks in the database
- Show amounts in two currencies, converted with `GOOGLEFINANCE`
- Record additional revenue and expenses

## Technologies

- Google Apps Script (V8)
- HTML, CSS and JavaScript for the forms
- Google Sheets as the interface and the database
- Google Sheets formulas, including `IMPORTRANGE` and `GOOGLEFINANCE`

## Architecture

| File | Used by | Purpose |
|---|---|---|
| **Master Dashboard** | Owners and managers | Manages clients, personnel, rates and settings |
| **Production Management** | Production team | Holds the task input sheet and one tab per client |
| **Employee Tracker** | Editors | Holds one tab per employee with their assigned tasks |
| **Financial Management** | Finance | Payroll, client revenue and income (unfinished) |
| **Database** | The scripts | Stores settings, histories and tasks |

```
                    Master Dashboard
                 (clients and personnel)
                           │
             ┌─────────────┼─────────────┐
             ↓             ↓             ↓
        Production  ←→  Employee      Database
        Management      Tracker          ↑
             │                           │
             └───── completed tasks ─────┘
                           ↓
                 Financial Management
```

### How the files find each other

Every file has a **REFERENTIAL TAB** with the links to all five files. The scripts read a link, take the spreadsheet ID from it and open that file.

| Cell | File |
|---|---|
| `F5` | Master Dashboard |
| `F8` | Production Management |
| `F11` | Employee Tracker |
| `F14` | Financial Management |
| `F17` | Database |

No spreadsheet ID is written in the code. A new copy of the system only needs its links updated in this tab.

### Design decisions

- **Separate files for separate roles.** Each team works in its own file instead of one large spreadsheet.
- **Buttons first.** Most actions run from a button or menu, so users control when data changes.
- **Triggers as support.** On-edit functions pass status changes along, and a timer function is meant to correct what they miss.
- **Keep history.** Changes are added as new dated records instead of replacing the old ones.
- **Templates.** New tracker tabs are copied from hidden template tabs, so they all share the same layout.

## Project Structure

```
Agency-Management-Tracker/
├── apps-script/
│   ├── master-dashboard/        Clients, personnel, rates and history
│   ├── production-management/   Task distribution, syncing and storage
│   ├── employee-tracker/        On-edit status sync
│   └── financial-management/    Payroll, revenue and income (unfinished)
└── screenshots/
    ├── forms/
    └── sheets/
```

Each folder is one Apps Script project attached to its spreadsheet. The `.js` files are the server code, which Apps Script shows as `.gs`, and the `.html` files are the forms. The Database file has no script of its own.

## Database

The Database is a Google Sheets file where each tab works like a table.

| Group | Tabs | Stores |
|---|---|---|
| Settings | `CLIENT-SETTINGS`, `PERSONNEL-SETTINGS`, `GENERAL-SETTINGS` | The current details of each client and person |
| Histories | `STATUS-`, `RATE-`, `REVISION-`, `LINK-`, `EMPLOYMENT-`, `REGULAR-EMPLOYEES-`, `CLIENT-ACQUISITION-`, `PERSONNEL-` and `CONTACT-INFO-HISTORY` | Every recorded change |
| Tasks | `PRODUCTION-TASKS`, `EMPLOYEE-TASKS`, and an `-ARCHIVED` and `-DELETED` version of each | Tasks moved out of the trackers |
| Finances | `ADDITIONAL-REVENUE`, `ADDITIONAL-EXPENSE` | Money recorded outside of tasks |

Settings hold the present, and histories hold the past. Each history record has a date and a lifecycle:

| Lifecycle | Meaning |
|---|---|
| Activated | Added for the first time |
| Adjusted | A detail was changed |
| Deleted | Removed from the active list |
| Reactivated | Added again after being deleted |

The scripts check the last lifecycle before saving. For example, an active client can't be added twice.

## Synchronization

| Method | Runs | What it does |
|---|---|---|
| Mirrored dashboard | Automatically | `IMPORTRANGE` shows the Master Dashboard's main tab in the other files |
| Forms | On save | Update the dashboard, settings, tracker tabs and history together |
| Input Task | Button | Sends new tasks to their client tabs |
| Distribute New Tasks | Menu | Copies tasks from the client tabs to the employee tabs |
| Production Status Sync | Menu | Updates client tabs using the employees' statuses |
| Complete Synchronization | Menu | Does both of the above |
| Store Data and Retrieve Data | Menu | Move approved and paid tasks to the database, or bring them back |
| `statusChange` | On edit | Passes one status change between Production and Employee files |
| `autoSync` | Timer | Corrects employee statuses using the Production file |

Tasks have no ID yet. They are matched by number, batch, date, employee and client.

Most Production functions use `LockService` so two of them can't change the same data at once.

## Project Status

I tested the main functions by running this code against a simulated version of the spreadsheets, not in live Google Sheets.

| Part | Status |
|---|---|
| Adding clients and personnel | Working |
| Client rates and revision expenses | Working |
| Archiving and deleting clients | Working |
| Sending tasks from Input Task | Working, with a [known issue](#production-and-synchronization) |
| On-edit status sync | Working in testing, but needs its trigger installed |
| Recording additional revenue and expenses | Working |
| Status sync, task distribution and timer sync | **Not working** |
| Payroll and client revenue | **Not working** |
| Income management | **Unfinished** |
| Compensation Tracker for regular employees | **Layout only** |
| Validation | **Under development** |

### Validation

**In place:** required fields, duplicate names, allowed currencies, missing sheets and lifecycle checks.

**Still missing:**

- Checking email addresses, phone numbers and negative amounts
- Warning about client names that don't exist in Input Task
- Comparing records between files. Some error messages mention Refresh, Reset and Reconcile, but these functions haven't been built.

## Screenshots

*All names, contact details and amounts are made up.*

### Master Dashboard

![Main dashboard](screenshots/sheets/main-dashboard.png)
![Client dashboard](screenshots/sheets/client-dashboard.png)
![Personnel dashboard](screenshots/sheets/personnel-dashboard.png)
![Settings](screenshots/sheets/settings.png)

### Production and Employee Trackers

**Input Task**
![Input task sheet](screenshots/sheets/input-task.png)

**Client tracker**
![Client tracker](screenshots/sheets/client-tracker.png)

**Employee tracker**
![Employee tracker](screenshots/sheets/employee-tracker.png)

### Database

![Client settings](screenshots/sheets/client-settings.png)
![Rate history](screenshots/sheets/rate-history.png)
![Status history](screenshots/sheets/status-history.png)

### Financial Management (unfinished)

![Income management layout](screenshots/sheets/income-management.png)

### Forms

*These were rendered from the HTML files with sample data, so the font may look different in Google Sheets.*

| Insert Client | Insert Personnel |
|---|---|
| ![Insert client form](screenshots/forms/insert-client.png) | ![Insert personnel form](screenshots/forms/insert-personnel.png) |

| Change Client Details | Adjust Client Rate |
|---|---|
| ![Change client details form](screenshots/forms/change-client-details.png) | ![Adjust client rate form](screenshots/forms/adjust-client-rate.png) |

| Retrieve Data | Generate Payroll |
|---|---|
| ![Retrieve data form](screenshots/forms/retrieve-data.png) | ![Generate payroll form](screenshots/forms/generate-payroll.png) |

## Setup

**The spreadsheets are not public**, so the code here can't run by itself. These are the steps for someone who has been given copies of all five files:

1. Paste the links to your five copies into the **REFERENTIAL TAB** of every file.
2. Open each file and allow `IMPORTRANGE` access when asked.
3. Reload the files. **Task Manager** or **Financials** should appear in the menu.
4. Run any menu item once and approve the permissions.
5. To use the triggers, add them in **Extensions → Apps Script → Triggers**:

   | File | Function | Event |
   |---|---|---|
   | Production Management | `statusChange` | On edit |
   | Employee Tracker | `statusChange` | On edit |

   Don't add a timer for `autoSync` yet, because it currently fails.

## What I Learned

The hardest part was the architecture. There was no blueprint, so I designed it as I worked and improved it each time a problem came up. Connecting five files into one system while keeping the data complete and correct was the biggest challenge.

- How to divide a system by the people who use it
- How to keep links and settings out of the code
- Why a record of past changes matters, especially for rates and payroll
- How difficult data integrity becomes when the same data is in more than one file

After this, I shifted my focus from Apps Script to building full applications with a real database.

## Known Limitations

### Production and Synchronization

- **Complete Synchronization, Production Status Sync, Distribute New Tasks and `autoSync` fail.** `getClients()` now returns full rows, but these functions still expect names. `autoSync` also has a misspelled variable.
- Distribute New Tasks also fails when there are no archived or deleted tasks.
- The manual syncs trust the employee's status, while `autoSync` trusts the Production file, so they could undo each other.
- **Input Task erases tasks whose client name isn't found**, without a warning.
- **Store Data can save the same tasks twice.** If all of a client's tasks are stored, they also stay in the client's tab.
- Retrieve Data skips tasks dated on the chosen start date. It also loses tasks if the client's tab is missing.
- The "sync in progress" message fails because Production Management has no `alert()` function.
- `EMPLOYEE-TASKS` is never filled, because its update functions aren't connected.

### Master Dashboard

- **Unarchiving a client or employee fails** and leaves an incomplete tab.
- **Employees and owners can't be deleted from the form**, because it calls the client function.
- Three menu items point to functions that don't exist: Insert New Client, Update Production Database and Update Employee Database. The INSERT + button is the way to add a client.
- Changing personnel details can show internal text such as `blankError` in the message.
- Deleting a client turns the other clients' converted amounts into fixed values.
- The primary currency is always USD, and revision expenses only support USD and PHP.
- If saving stops halfway, the steps already completed are not undone.

### Financial Management

- **Payroll reports are empty**, because the client names are read incorrectly.
- **Client revenue fails**, because it looks for old tab names such as `RATE-CHANGES`.
- Income management computes values but doesn't write them to the sheet.
- Reports don't include tasks moved to `PRODUCTION-TASKS`.
- Additional revenue and expenses are converted only between USD and PHP.

### Sheets and Data

- Client amounts are hidden in the Production and Employee files, but they may still be readable because the formula imports them.
- Some sample data doesn't match between files. For example, Owner A is a client acquirer in the dashboard but not in the database, and the dashboard's Position List is empty.
- Some `LINK-HISTORY` records have no client name.
- A few labels are misspelled or wrong, such as "Expense Expense" and "Curency".
- Temporary tabs and testing functions haven't been removed.

## Future Improvements

- Fix the limitations above, starting with synchronization
- Finish the validation system and Financial Management
- Give every task, client and person a permanent ID
- Choose one source of truth for task status
- Move repeated functions into a shared Apps Script library
- Rebuild it as a full application with a backend and a real database
- Prepare a version that other agencies can buy and set up

## License

**All rights reserved.** You're welcome to read the code, but you may not use, copy, modify or sell it without my written permission. See [LICENSE](LICENSE).
