# Service Center Management System

A Windows desktop application for a walk-in repair/service shop.
Built with **Python + Tkinter** (GUI) and **SQLite** (local database) — no
internet connection or server required. All data stays on your own PC in
a single file: `service_center.db`.

## Latest changes

- **Parts Supplied in Job Inward no longer has a predefined checklist.**
  It opens empty — add only the parts relevant to this job with the new
  **Add Part** button, which asks for a part name and then gives you
  **Make, Model, Sr. No., Capacity** to fill in as needed, plus the
  usual Description box (active once its checkbox is ticked). Save /
  Edit / Delete Field / Clear all work as before, and there's now a
  **Close** button right after Clear.
- **Part Returned's "Select Part" dropdown** now shows a
  **"Select from Parts Supplied"** placeholder until you actually pick
  one of the currently-checked parts.

- **New "Dealer" button in Job Inward**, right next to Update Status. Opens
  a Dealer / Parts Purchase window tied to the currently loaded job (the
  job must be saved first), where you can record: Dealer Name, Dealer
  Bill, Purchase Date (with a built-in calendar picker), Part Name, Part
  SR No, Warranty, Rate ₹, Qty., Fare Charges, and an auto-calculated
  Total ₹ (Rate × Qty + Fare Charges — still editable if you need to
  override it). A Payment section records the Payment Date (also with a
  calendar picker), Payment Send By (Bank / UPI), and a Transaction
  Details box that appears once a payment mode is chosen. Every entry is
  listed in a table at the bottom of the window — click a row to load it
  back into the form for editing, or use Delete Selected to remove it.
  You can add as many dealer/part entries as needed per job.

- **App title now includes your company name** — once Company Profile is
  saved, the window and header show e.g. "Micro System Service Center
  Management System" automatically.
- **All Records** now has a **Delete** button (enabled only once you
  select a row) to permanently remove a job record.
- **Job Outward** has a new **Payment** section — Cash / Bank / UPI
  dropdown, with a Transaction Details box that appears only for Bank or
  UPI.
- **Three new tabs** for sending jobs out to a repair partner (e.g. for
  motherboard/chip-level work) and tracking their return:
  - **Partner** — add Partner Name / Mo No / Partner Address once; every
    partner you add is instantly available to pick from a dropdown
    elsewhere. Includes a Delete button for removing a partner.
  - **Job Send** — pick a Job No and it auto-fills (read-only) Model
    Name, Sr. No, and Physical Damage from that job; pick a Partner,
    set the Send Date, and click Send Job. A "Pending With Partner"
    list shows everything sent but not yet returned.
  - **Job Return from Partner** — pick a pending sent job and click
    "Job Return (Select)" to load all its details read-only. Set Status
    to **Fixed** or **Not Repairable** — a **Payment to Partner** section
    (amount, date, Cash/Bank/UPI with transaction details, a Given
    Amount box, and a live-calculated Balance Amount) only appears when
    the status is Fixed.
- **Job Inward's Customer Name** is now a searchable dropdown that
  remembers every customer you've saved — picking a returning customer's
  name auto-fills their Mobile No and Address.

- **Job numbering now starts from Job Start No correctly.** Clicking
  "New Job" a few times while testing (before saving a real job) no
  longer permanently skips numbers — saving the Company Profile
  re-syncs the counter back to Job Start No as long as no job has been
  saved yet.
- **Theme now persists across restarts.** Choosing Dark (or Light/System)
  is saved and reloaded automatically the next time you open the app,
  instead of always resetting to Light.
- **System theme** now actually reads Windows' own light/dark app setting
  each time it's applied (requires Windows 10 1809+/11 with that setting
  available in Settings > Personalization > Colors).
- **Job Outward WhatsApp messages now include full job details** —
  customer name, Job No, device model, status, and the **estimate
  amount in bold** (`*₹amount*`, WhatsApp's own bold formatting) —
  not just the text typed in the Remarks/Description box. Your typed
  note is still included, appended at the end.

- **Clear** in Job Inward no longer generates a new Job No — it only
  wipes the input fields. Only the **New Job** button advances the job
  number/counter now.
- **Company Profile** now has a second **Address Line 2** box, so long
  addresses don't get cramped into one field. The raw logo file path is
  no longer displayed (just the logo preview).
- **Tab order** is now Company Profile → Job Inward → Job Outward → All
  Records.
- **Theme** switch is now a dropdown (Light / Dark / System) instead of
  three buttons. Selecting **System** reads Windows' own light/dark
  setting and matches it.
- All labels, entries, and tab titles are now **bold** with a
  **slightly larger** font throughout the app.
- The header now shows your **company logo** (from Company Profile) next
  to the app title instead of an icon, and the app window/taskbar icon
  uses the same bundled artwork (`assets/app_icon.ico` /
  `assets/app_icon.png`) — see the exe-building section for baking it
  into the `.exe` itself.

## Running it with NO command-prompt / console window

Windows shows a black console window whenever a script is run with
`python.exe`. To make sure **only the app window opens**, use one of these
(in order of recommendation):

**Option 1 — Double-click `Run_RepairAdda.vbs` (easiest, most reliable)**
This launches the app silently no matter how `.py`/`.pyw` files are set up
on your PC. Just make sure `service_center_app.pyw` is in the same folder
(it is, by default). Nothing will flash on screen — the app window simply
appears.

**Option 2 — Double-click `service_center_app.pyw`**
Windows runs `.pyw` files with `pythonw.exe`, which has no console at all
(this is different from `.py`, which Windows runs with `python.exe` and
always shows a console first). This only works if double-clicking `.pyw`
files is set to open with Python on your PC (it is by default after a
normal Python installation).

**Option 3 — Build a Windows `.exe` (best for daily use, no Python needed)**
See the "Building a Windows .exe" section below and use the
`--noconsole` flag — this produces a single `.exe` that never shows a
console, and doesn't require Python to be installed on the shop PC at all.

> Running `python service_center_app.py` directly from a command
> prompt will always show that command prompt, because a command prompt
> is what you're running it from — that's expected and not a bug. Use one
> of the three options above for click-and-go, console-free launching.

## Features

- **Company Profile** — company name, address, city, state, job-number
  prefix, starting job number, digit padding, and a logo. Once this is
  filled in and saved, the app opens straight to **Job Inward** every time
  you start it (instead of Company Profile).
- **Job Inward** — Job No, Customer Name, Address, Mobile No, Model Name,
  Sr. No, Description of Issue, Physical Damage, Login Password, Estimate
  Price (₹), and Status (Inward / In Progress / Waiting for Parts / Job
  Done).
  - **New Job** and **Clear** buttons sit right at the top next to Save.
  - Changing the Status dropdown to **Inward** or **Waiting for Parts**
    immediately opens WhatsApp with a message pre-filled for the customer.
    For **Waiting for Parts**, the message text is pulled from the
    Remarks/Description box (so you can type exactly what to tell them).
  - A dedicated **Send WhatsApp** button lets you (re)send a message for
    the currently selected status at any time.
  - **Update Status** quickly updates just the status of an already-saved
    job (and triggers WhatsApp if relevant) without retyping the form.
  - **Print Job Sheet (PDF)** generates a printable job sheet — company
    header + logo, job & customer details, issue, damage, remarks, and a
    signature line — and lets you save/open it as a PDF.
- **All Records** — search box across all fields, **Show All**,
  **Import CSV**, **Export CSV**, and a **Monthly Breakup** button (opens
  a window totalling jobs, jobs done, and total estimate value per
  month). The table shows a **Delivery Date** column right after Status.
  Double-clicking a record opens it in Job Inward (if still active) or
  Job Outward (if already Job Done).
- **Job Outward** — pick a job marked "Job Done" from the dropdown, **Load
  Job** / **Clear**, outward date (defaults to today, editable), pickup
  person's name & mobile. All of the same job-inward details (customer,
  mobile, address, model, sr. no, inward date, estimate price, issue
  description, physical damage) are shown read-only so you don't have to
  flip tabs to check anything. Choose a status with the **Ready for
  Delivery / Delivered / Cancelled** buttons, type a note in
  Remarks/Description, then **Update Status** to save — this also sends
  WhatsApp automatically for Ready for Delivery / Cancelled, using your
  typed note. A **Send WhatsApp** button is also available to resend
  manually. Marking **Delivered** stamps the Delivery Date shown in All
  Records.
- **Theme switcher** — Light / Dark / System buttons in the top-right
  header, applied instantly across every tab.
- **Bigger, bold tab labels** and a color-coded button set (each action —
  New, Save, Update, Clear, WhatsApp, PDF, etc. — has its own distinct
  color) for a clearer, more modern look.

## Requirements

- Python 3.9+ (Windows already includes Tkinter and `pythonw.exe` with the
  standard python.org installer — tick "tcl/tk and IDLE" during install;
  it's ticked by default).
- **fpdf2** — required for the Print Job Sheet (PDF) feature:
  ```
  pip install fpdf2
  ```
- Optional: **Pillow**, only for the logo thumbnail preview in Company
  Profile:
  ```
  pip install pillow
  ```

The database file `service_center.db` and an `assets` folder (for the
logo) are created automatically next to the script the first time you run
it.

## About the WhatsApp messages

The app uses WhatsApp's free "click to chat" link
(`https://wa.me/<number>?text=...`). This opens WhatsApp Desktop or
WhatsApp Web with your message already typed in — you just press **Send**.
This works with no account/API setup, but it is **not fully automatic**;
a human still clicks Send once the chat window opens (WhatsApp does not
allow free, unattended automatic sending). If you later want messages to
go out with zero clicks, that requires a paid WhatsApp Business API
provider (e.g. Twilio, Gupshup, Meta Cloud API) — only the `send_whatsapp()`
function near the top of `service_center_app.py` would need to change;
the rest of the program stays the same.

Mobile numbers are assumed to be 10-digit Indian numbers and are
automatically prefixed with the `91` country code. If you serve a
different country, edit the `send_whatsapp()` function.

## Building a Windows .exe (optional, recommended for daily use)

To get a double-click-able program with **no console window at all**, its
own **logo as the app/taskbar icon**, and no need for Python to be
installed, package it with **PyInstaller** on a Windows machine:

```
pip install pyinstaller fpdf2
pyinstaller --onefile --noconsole --icon "assets\app_icon.ico" --name "RepairAdda" service_center_app.py
```

- `--noconsole` fully suppresses the black command-prompt window — the
  finished `.exe` will never show one even if double-clicked directly.
- `--icon "assets\app_icon.ico"` bakes the bundled Repair Adda logo (already
  generated from your artwork, in the `assets` folder) in as the `.exe`'s
  icon, so it shows up on the taskbar, in File Explorer, and as a desktop
  shortcut icon.

After building, copy the whole `assets` folder next to the finished
`RepairAdda.exe` in the `dist` folder (PyInstaller only bakes the icon
into the `.exe` file itself — the app still needs `assets/app_icon.png`
alongside it at runtime for the small logo shown in the app's header, plus
anywhere your own company logo is stored via Company Profile).

The finished `RepairAdda.exe` will be in the `dist` folder. Copy it
(together with the `assets` folder) to a permanent folder (e.g.
`C:\RepairAdda\`) and run it from there — the app will create
`service_center.db` next to the `.exe` on first run. Make a desktop
shortcut to that `.exe` for one-click access.

> Note: PyInstaller must be run on Windows to build a Windows `.exe` (it
> does not cross-compile from Linux/Mac) — this needs to be run on your
> own Windows machine using the exact command above.

## Backing up your data

Everything is stored in `service_center.db` (SQLite) next to the program.
To back up, copy that file somewhere safe (USB drive, cloud folder, etc.).
To restore, copy it back before starting the app.

## Folder structure

```
service_center_app.py     the application source (run with python.exe - shows a console)
service_center_app.pyw    the SAME app - double-click this for no console
Run_RepairAdda.vbs        double-click this for a guaranteed silent launch
service_center.db         local database (auto-created on first run)
assets/                   stores the Repair Adda logo + your own company logo
README.md                 this file
```
