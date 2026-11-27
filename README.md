\# Meal Management System



A lightweight, full-stack web application built on Google Apps Script and Google Sheets to manage daily meals, bazar expenses, member deposits, and automated monthly settlements. It eliminates manual notebook calculations and gives shared apartments, hostels, and messes a transparent digital ledger without requiring any paid hosting or external database.



\## Overview



This system transforms a standard Google Spreadsheet into a responsive, mobile-friendly web portal with role-based access for Managers and Members. All records are stored securely inside structured tabs in Google Sheets, while the frontend provides real-time meal rate calculations, batch entry forms, email notifications, and historical month archives.



\## Key Features



\### Authentication and Access Control

\- \*\*Passwordless Email OTP Login\*\*: Members sign in using a 6-digit verification code sent directly to their registered email address.

\- \*\*Built-in Security Safeguards\*\*: Includes a 10-minute code expiration window, daily OTP request limits, temporary lockout protection after failed attempts, and persistent 7-day browser sessions.

\- \*\*Role-Based Views\*\*:

&#x20; - \*\*Manager Console\*\*: Full control over daily meal entries, bazar expenses, member deposits, member status management, bazar duty assignments, manual email triggers, and month-end closing. Managers can also switch to their personal view with a single click.

&#x20; - \*\*Member View\*\*: Clean, read-only dashboard displaying overall mess metrics, personal meal logs, deposit history, bazar participation, and past archived months.



\### Daily Operations and Live Calculations

\- \*\*Real-Time Financial Dashboard\*\*: Automatically calculates Total Bazar, Total Meals, current Meal Rate, Cash in Hand, and each member's individual Balance or Due status after every entry.

\- \*\*Single and Batch Meal Entry\*\*: Record Breakfast, Lunch, Dinner, and Guest meals for multiple members at once or tap an existing entry to update or delete it.

\- \*\*Bazar Tracking and Duty Assignments\*\*: Log grocery runs with one or two members, assign upcoming bazar dates with automatic email reminders, and clear active assignments automatically once the expense is recorded.

\- \*\*Deposit Ledger\*\*: Track individual member deposits with full edit and delete support for managers.



\### Automation and Month-End Closing

\- \*\*Scheduled Email Notifications\*\*: Supports automated weekly status reports and low-balance alerts whenever a member's balance drops below a configurable threshold.

\- \*\*One-Click Month Reset and Archive\*\*: Saves final monthly totals for every member into a permanent `Archive` sheet, emails the month-end settlement summary to all active members, resets active transaction logs, and rolls over to the next month.



\## Project Structure



```text

├── Code.gs            # Server-side API, Google Sheets CRUD operations, OTP authentication, and email triggers

├── Index.html         # Main HTML shell, layout structure, and safe client-side script loader

├── Stylesheet.html    # Responsive CSS styling, layout grids, status badges, and toast notifications

└── JavaScript.html    # Frontend state management, dynamic table rendering, and form event handlers

```



\## Google Sheets Database Schema



Running the setup function automatically generates and formats seven tabs inside your spreadsheet:



| Sheet Name | Columns | Purpose |

| :--- | :--- | :--- |

| \*\*Members\*\* | `Name`, `Email`, `Role`, `Status`, `LowBalanceAlertSent` | Stores member profiles, roles (`Manager` or `Member`), active status, and alert flags |

| \*\*Settings\*\* | `Key`, `Value` | Stores configuration values like `LowDepositThreshold`, `WeeklyEmailDay`, `CurrentMonth`, and active bazar assignments |

| \*\*MealEntries\*\* | `Date`, `Member`, `Breakfast`, `Lunch`, `Dinner`, `GuestMeal`, `Timestamp` | Logs daily meal counts per member |

| \*\*BazarEntries\*\* | `Date`, `Member1`, `Member2`, `Amount`, `Timestamp` | Records grocery expenses and participating shoppers |

| \*\*Deposits\*\* | `Date`, `Member`, `Amount`, `Timestamp` | Tracks cash deposits made by each member |

| \*\*Archive\*\* | `MonthName`, `Name`, `TotalDeposit`, `TotalMeal`, `MealRate`, `GrossMeal`, `DuePayment`, `ArchivedDate` | Preserves final monthly summaries after a month is closed |

| \*\*Sessions\*\* | `Token`, `Email`, `ExpiresAt` | Manages active user login tokens |



\## How to Install and Deploy



\### Step 1: Create the Google Sheet and Apps Script Project

1\. Open Google Drive and create a new \*\*Google Sheet\*\*.

2\. From the top menu, navigate to \*\*Extensions > Apps Script\*\*.

3\. Delete any placeholder code inside `Code.gs` and paste the contents of `Code.gs` from this repository.

4\. Click the \*\*+\*\* icon next to \*\*Files\*\* in the left sidebar and create three HTML files named `Index`, `Stylesheet`, and `JavaScript` (Apps Script adds the `.html` extension automatically).

5\. Paste the corresponding code into each file and press \*\*Ctrl + S\*\* (or \*\*Cmd + S\*\*) to save all files.



\### Step 2: Initialize the Database and Add the Manager

1\. In the Apps Script toolbar, select `setupSystem` from the function dropdown menu and click \*\*Run\*\*.

2\. Review and accept the Google account authorization prompts so the script can manage your spreadsheet and send emails.

3\. Return to your Google Sheet, open the \*\*Members\*\* tab, and add the Manager in row 2:

&#x20;  - \*\*Name\*\*: Manager Name

&#x20;  - \*\*Email\*\*: manager@example.com

&#x20;  - \*\*Role\*\*: `Manager`

&#x20;  - \*\*Status\*\*: `Active`

&#x20;  - \*\*LowBalanceAlertSent\*\*: `FALSE`



\### Step 3: Set Up Automated Email Triggers (Optional)

1\. Open the \*\*Settings\*\* tab in your Google Sheet to customize `LowDepositThreshold` (default is `100`), `WeeklyEmailDay` (default is `FRIDAY`), or `WeeklyEmailHour` (default is `8`).

2\. Back in the Apps Script editor, select `installTriggers` from the function dropdown and click \*\*Run\*\* to activate automated weekly reports and low-balance checks.



\### Step 4: Deploy as a Web App

1\. Click \*\*Deploy > New deployment\*\* in the top-right corner of the Apps Script editor.

2\. Click the gear icon beside \*\*Select type\*\* and choose \*\*Web app\*\*.

3\. Configure the deployment settings:

&#x20;  - \*\*Execute as\*\*: `Me`

&#x20;  - \*\*Who has access\*\*: `Anyone`

4\. Click \*\*Deploy\*\* and copy the generated \*\*Web app URL\*\*.

5\. Open the link in your browser and sign in using the Manager email address you added to the \*\*Members\*\* sheet.



\## Updating the Application



If you modify any file in the Apps Script editor later:

1\. Save your changes across all files.

2\. Click \*\*Deploy > Manage deployments\*\*.

3\. Click the \*\*Edit\*\* (pencil) icon on your active deployment, change \*\*Version\*\* to \*\*New version\*\*, and click \*\*Deploy\*\*.



\## Custom Web Development and Automation



Need a custom Google Apps Script tool, business automation workflow, or a modern website built for your project or company? Feel free to explore my work and get in touch at \[naimreza.com](https://naimreza.com) for custom web development, WordPress and WooCommerce solutions, and tailored business software.

