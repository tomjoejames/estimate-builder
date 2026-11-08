# Estimate Builder

A small web app for producing Creative Event Organizers estimates. It opens the
existing `.docx` estimates, lets you edit them in a form, calculates every total
automatically, and writes out a Word file that is visually identical to the
original — same letterhead, same footer band, same table styling.

## Running it

Build the app once:

```bash
node build.js
```

That produces **dist/Estimate Builder.app**. Double-click it — the browser opens
on the estimate builder and stays there. Closing the app quits it. Drag it to
your Applications folder or the Dock if you want it to hand.

It also produces **dist/Estimate Builder.zip** — the whole thing in one file:

```
Estimate Builder/
  Estimate Builder.app        double-click on macOS
  Estimate Builder.command    macOS, plain-script alternative
  Estimate Builder.bat        Windows launcher, after Setup
  Read me first.txt           how to open it, and where data is kept
  app/                        the application — and its source
  windows/
    Setup.bat                 Windows: run this once, it does everything
    Build EXE.bat             Windows: builds a real .exe
    _get-node.ps1             shared helper (downloads Node if needed)
    launcher.cs               source of the .exe
```

`app/` is both the running application and the full source — `node build.js`
inside it rebuilds this whole package.

Keep it as a backup or pass it to another machine. The archive deliberately
leaves out `samples/` — those are real client estimates, and an archive like
this tends to get forwarded.

**Opening it on another Mac:** macOS may say the app "cannot be opened because
it is from an unidentified developer". Right-click the app, choose **Open**, and
confirm — once. That's Gatekeeper reacting to an app that isn't signed with an
Apple developer certificate, which costs a paid membership; it isn't a sign that
anything is wrong.

## Windows

### Setting it up

Unzip, open the `windows` folder, double-click **Setup.bat**. It does the lot:
finds Node.js or fetches a private copy, checks the application loads, creates
the data folder, puts a shortcut on the Desktop, and starts the app.

**No administrator rights are needed.** If Node isn't on the PC, a portable copy
is unpacked into `runtime\node` beside the app rather than installed into
Windows — nothing on the machine is changed, and uninstalling is deleting the
folder. The download is checked against the SHA-256 checksum published by
nodejs.org before anything is run.

After that, start it from the Desktop shortcut or `Estimate Builder.bat`.

### Making a real .exe

Double-click **windows\Build EXE.bat**. It produces:

```
build/Estimate Builder/
  Estimate Builder.exe        double-click to run
  runtime/node/               its own copy of Node
  app/                        the application
build/Estimate Builder.zip
```

That folder is **fully self-contained** — it carries its own Node runtime, so it
runs on a PC with nothing installed. Copy the folder or the zip anywhere.

Nothing needs installing to build it: the C# compiler used ships with the .NET
Framework that's part of Windows. The `.exe` is a launcher that starts the app
and stops it again when you close the window — an exe beside its files, the way
most Windows applications are laid out, not a single fused binary.

### What I could and couldn't test

These scripts were written on a Mac, so **the Windows scripts have not been run
on Windows**. What was verified:

- `launcher.cs` **compiles cleanly** (0 warnings, 0 errors).
- The batch files parse structurally — balanced blocks, delayed expansion
  declared where `!vars!` are used, CRLF line endings, and **pure ASCII**, since
  `cmd.exe`'s default codepage turns typographic dashes into mojibake.
- Every path the scripts compute resolves to a file that exists in the archive.
- The Node download URL, its published checksum file, and the archive's internal
  folder layout were all fetched and confirmed.
- The application itself was run from `app/` — the exact folder Windows uses —
  against all three sample documents.

What can't be checked from here: `cmd.exe` and PowerShell actually executing,
and `csc.exe` being present. If something misfires on first run, the scripts
print what failed and what to do instead.

Opening it a second time doesn't start a second copy; it just brings the
existing one back up in the browser.

Or run it straight from the project folder:

```bash
node server.js
```

Then open **http://localhost:4000**. `PORT=8080 node server.js` picks a
different port; if the port is busy the app steps to the next free one and
prints the address it settled on.

No installation step and no dependencies — it uses only what ships with Node
(18 or newer).

### What the bundle does and doesn't contain

It carries the whole application — server, interface, and the stationery it
builds documents from — but **not Node itself**. The Node installed by Homebrew
is a small stub that depends on a tree of libraries outside the bundle, so
copying it in would produce an app that breaks as soon as those move. The
launcher finds Node instead, looking in the places it actually installs
(Homebrew, /usr/local, MacPorts, nvm, fnm, volta) rather than relying on `PATH`
— Finder starts apps with a bare `PATH`, which is the usual reason a bundle like
this works in a terminal and fails on double-click. If no Node is found you get
a dialog offering to open nodejs.org.

So: the app is self-contained on any Mac that has Node. It is not a single
portable binary for a machine that doesn't.

**Windows:** `dist/Estimate Builder.bat` runs the same application. Copy the
whole `dist` folder across and double-click the `.bat`. A true `.exe` has to be
built on Windows — it can't be produced or tested from a Mac — so this is a
launcher rather than a compiled binary.

### Where your data lives

| | |
|---|---|
| Run from the bundle | `~/Library/Application Support/Estimate Builder` |
| Run with `node server.js` | `./data` in the project folder |

Keeping it outside the bundle means replacing or rebuilding the app never
touches your estimates, customers, vendors or inventory. Set `ESTIMATE_DATA_DIR`
to put it somewhere else.

Everything is plain JSON — `estimates.json` (every job with its quotation,
invoice, booking list, dates and payments), `customers.json`, `vendors.json`,
`inventory.json`, `accounts.json`. The **Backup** tab shows the folder, and
**Download a backup** gives one `.json` file holding all of it. **Restore from a
backup** puts such a file back; whatever was there is first saved alongside as
`before-restore-<time>.json`, so a wrong file can be undone.

A data file that becomes unreadable is **set aside**, not silently treated as
empty — it's renamed to `<name>.json.corrupt-<timestamp>`, a warning is printed,
and that list starts empty rather than the next save overwriting it.

## The tabs

**Jobs** — the home page: a board with one column per stage of the work.
**Write document** — write or edit a document, with a live A4 preview beside
it. A banner says whether it's a job's estimate, quotation or invoice, and
**Save** writes it back to the right place. **Calendar** — confirmed jobs by
month. **Payments** — confirmed work only: billed, received and outstanding.
**Customers**, **Vendors**, **Inventory** — the address books and price list.
**Backup** — where the data lives, and one-click backup and restore.

## The workflow

```
Estimate → Quotation → Work confirmed → Invoice → Payment received → Vendors paid
```

Each job card carries a coloured light — **red** needs attention now (the
event is over and money is still due, or it's within three days and bookings
aren't confirmed), **amber** is coming up or waiting on someone (event this
week, quotation with the customer, part paid), **green** is fine. The same
colours mark events on the Calendar. Finished steps inside a job fold to a
single line; click one to open it.

The **Jobs** board has a column for each stage — *Estimates*, *Quotations*,
*Confirmed work*, *Invoiced*, *Completed* — and every job card has one button:
the next thing to do (*Make quotation*, *Customer said yes*, *Make invoice*,
*Record payment*, *Pay vendors*). Open a job to see every step in order; a
yellow **What to do now** box at the top says what's due, and steps that can't
happen yet are greyed out with a padlock saying why.

1. **Estimate** — a price you worked out. Not a commitment: it isn't on the
   calendar and nothing is owed.
2. **Quotation** — *Make quotation* copies the estimate. Edit and send it; the
   estimate is left as it was.
3. **Work confirmed** — when the customer says yes, enter the date (read from
   "Event Date" for you to check), times and venue, and press *Customer has
   confirmed*. That puts it on the calendar and makes the **booking list**:
   every line becomes something to book, with the vendor and their cost filled
   in from **Inventory** where the item is linked to one. It shows what you
   charge, what vendors cost and the margin. *WhatsApp booking* sends each vendor
   just their items, the date and venue; *Print* gives a tick-off sheet.
   *Undo* is there until the invoice is raised.
4. **Invoice** — copied from the quotation; only for confirmed work. Payments
   are counted against the invoice total from then on.
5. **Payment received** — part or full payments (an advance can be recorded as
   soon as the work is confirmed). *Payment QR* opens a scan-to-pay code for the
   balance.
6. **Pay vendors** — what each vendor is owed from the booking list, paid, and
   due. *GPay QR* opens a code with the amount filled in; then record it.

The order is enforced: no confirmation without a quotation, no invoice or
payment without a confirmation.

**Moving a job forwards or back.** Drag its card to another column on the
board, or use the **Stage** dropdown at the top of a job. Forwards does the
steps in between (making the quotation or invoice); confirming needs the event
date, so a move past *Work confirmed* opens the job there for you to enter it.
Backwards asks first and says what will change: sending an invoiced job back
to *Quotation* takes the invoice off and un-confirms the work. Documents taken
off are kept in the job's history, and the booking list and dates are kept. A
job with payments recorded can't be sent back before *Work confirmed* — remove
the payments first. *Completed* isn't a place to drag to: a job gets there by
itself once it's paid in full and the vendors are settled. Estimates and quotations never appear under
Payments.

Linking inventory items to vendors is what makes the booking list fill itself
in: on the **Inventory** tab, each item has a **Vendor** and a **Vendor cost**
(what they charge you per unit; **Rate** is what you charge). Matching a line to
an item allows for different wording — "LED WALL – P3 – With Processor" finds
"LIVE LED Wall" — and a line with no readable quantity gets the vendor but no
invented cost.

## Formatting text

Descriptions and notes are small word-processor boxes. **Select some words**
and a small dark bar pops up just above them — **B**, *I*, U, size, colour (the
swatches are the letterhead's red, navy, teal and the notes' plum) and ✕ to
clear — and only those words change. Click anywhere else and it goes away.
With nothing selected, ⌘B / ⌘I / ⌘U format the whole line. Enter starts a new line within the description. Pasting brings in plain
text only.

All of it goes into the Word file, and opening a document reads it back — a
description with one bold word comes back with that word bold.

## Long documents

A document longer than one page carries onto page 2, 3… properly: every page
has the letterhead and the address band, and repeats the customer block, the
title, the event details and the column headings, with **Page 1 of 2** under
the title so each sheet clearly belongs to the same document. A line is never
split across a page, and the totals stay together.

The Word file breaks its pages exactly where the preview does: each page is its
own complete table, so the header block shows on every page in any viewer
(Word, Pages, Google Docs, phone previewers), not only in Word.

That needed a change in how the Word file is built. The original estimates keep
the whole table inside a floating text box of fixed size, which can't flow onto
another page — a long estimate was simply cut off. Generated files put the table
in the body of the page instead, with the header rows marked to repeat. The
company seal and signature, which floated at a fixed spot on page 1, now sit in
the signature block, so they always land with the signature. Untick *Print the
company seal & signature* to leave them off.

## Saving

**Save** stores the document and does two more things:

- **The customer goes on file** — name, phone, contact person and address. Next
  time, pick them from the *Existing customer* dropdown instead of retyping.
  Editing the name or phone by hand detaches the document from the picked
  record, so you can't rename an existing customer by accident.
- **New services go into inventory** — any line whose description isn't already
  there is added with its unit and rate. Only priced lines qualify: a line needs
  a per-unit rate to be worth offering again, so heading and note rows ("CARPET
  for stage front", "NO Parking") and one-off lines with a hand-typed amount are
  skipped. Matching is on the exact description, so a line worded differently
  from an existing item will be filed as a separate entry — tidy those up in the
  Inventory tab.

## Vendors

The people and firms you hire in, one row each:

| Field | |
|---|---|
| **Name** | The vendor or firm. |
| **Service offered** | What they supply, in your own words. |
| **Category** | Sound, Lighting, Power, Staging… — used to group the list. |
| **Phone** | **WA** messages them on WhatsApp; greyed out until the number is usable. |
| **GPay number** | A phone number or a UPI id (`name@okhdfcbank`). **QR** shows a scannable code — see *QR codes* below. |

The list is grouped by category, with uncategorised vendors at the top so they
don't get buried. The search box matches on any field — name, service, category,
phone or GPay id — so "truss" finds both the rigging firm and the lighting
vendor who mentions trussing. The category dropdown narrows it further.

Category and service suggestions are shared with Inventory, so both stay on the
same vocabulary rather than drifting into near-duplicates.

**+ New vendor** opens a short form and saves straight away. Wherever a vendor
is chosen — a job's booking list, or Inventory — click the box, type a few
letters of the name, service or category, and pick from the list (arrow keys
and Enter work). If they aren't there, the list offers **Add “…” as a new
vendor**: the quick form opens with the name filled in, and once saved they're
picked. On a booking list, choices save by themselves. Press **Save changes** to keep edits made in the list — the list is stored in
`vendors.json`. Link a vendor to items on the **Inventory** tab and they're
suggested automatically on each job's booking list.

## Bringing a total to a round figure

Under the totals: **Make the Grand Total ₹ [2,00,000] → Apply**.

Every line keeps its share and absorbs the change through its **rate**;
quantities are never touched. Each new rate is rounded **up** to a clean figure
— whole rupees under ₹100, tens under ₹1,000, hundreds above — so there are no
odd amounts like ₹2,168.43 on the document. Rounding up overshoots slightly, so
a **Less: Discount** line is added that brings the Grand Total to exactly the
figure asked for. Every amount, including the discount, is in whole rupees.

**Undo** puts the original rates and discount back. You can also type a
discount by hand in the **Discount ₹** box.

Inventory remembers the rate a line had *before* the first re-target, so
rounding a quote up doesn't quietly ratchet your standard prices upward from one
document to the next.

## Payments

Only confirmed work is here — an estimate or quotation isn't owed yet. Track
what comes in against each confirmed job. Each payment records a
date, amount, **method** (Cash / NEFT / UPI) and **who received it** (Shine /
Nimitha / Tom / Sojan), plus an optional note.

Partial payments are the normal case — record as many as you like and the
balance follows. A document is *Unpaid*, *Part paid* or *Paid*. The strip along
the top totals what has been billed, received and is still outstanding, and you
can filter to just the outstanding or settled ones.

## QR codes

### Receiving a payment

On the **Payments** tab: pick the account, type the amount, add a note if you
want, and press **Show QR**. The customer scans it with GPay, PhonePe, Paytm or
their bank app and the amount is already filled in — they just confirm.

Every outstanding document also has a **Request** button that opens the same
code with the balance and reference already filled in.

The dialog can **save the code as an image**, **copy it** (the image itself,
ready to paste into a chat), send a **WhatsApp** message, or **print** it on a
sheet of its own.

### Vendors

The **QR** button beside a vendor's GPay field shows a code for paying them.

### One thing that matters about UPI

A payment QR has to carry a **UPI id** — `name@okhdfcbank`, `9840112233@ybl`.
**A plain phone number is not a UPI id**, and there is no reliable way to turn
one into a working handle, because it depends on which app that person banks
with.

So:

- Give an account or vendor a **UPI id** → a real scan-to-pay code.
- Only a **phone number** → the code carries the number as plain text, and the
  dialog says plainly that scanning it will not open a payment.

The four accounts are created with the names already used on the payments page
and **blank UPI ids**. They're left blank deliberately — a made-up id would
produce a code that quietly pays the wrong place. Fill them in under *UPI
accounts* on the Payments tab.

The QR encoder is written from the ISO/IEC 18004 tables rather than pulled in as
a dependency, and `scripts/verify-qr.js` checks it by rendering codes across
every version and error-correction level and reading them back with the system
barcode scanner.

## WhatsApp

The **WhatsApp** button opens a chat with the customer at
`wa.me/91<number>`, prefilled with a summary — reference, event, the totals, and
paid/balance once payments exist. Numbers are normalised, so `98404 12345`,
`+91 98404 12345` and `098404 12345` all work.

**It sends text, not the file.** WhatsApp gives no way to attach a document from
a link, so download the `.docx` and attach it yourself in the chat that opens.

The phone number is kept for the customer record and for this button — it is
deliberately **not** printed on the document, so output stays identical to the
original stationery.

## Line items

| Column | Meaning |
|---|---|
| **#** | Serial number. Click it to toggle a line between numbered and unnumbered; drag it to reorder. |
| **Description** | Prints in the wide middle column. |
| **Qty** / **Unit** | Print together in the *Rate / unit* column — `500` + `nos` prints as `500 nos`. |
| **Rate** | Price per unit. Drives the amount but is not printed. |
| **Amount** | **Qty × Rate**, calculated for you. |

Type directly into **Amount** to pin a figure that isn't a clean Qty × Rate —
the box turns amber to show it is fixed. Clear the box to hand control back to
Qty × Rate.

Lines with a zero amount print with an empty Cost cell, which is how the
original documents handle heading and spacer rows.

## Totals

Everything below the line items is calculated and cannot drift:

```
Total          = sum of all line amounts
Professional   = Total × percentage       (percentage is editable, default 10%)
Grand Total    = Total + Professional
```

Untick **Professional charges** to leave that row out of the document
altogether. Figures use Indian digit grouping (`1,67,200.00`).

## Buttons

- **New** — a fresh estimate, with the standard notes and signature prefilled. `⌘⇧N`
- **Open .docx** — read an existing estimate back into the editor. `⌘O`
- **WhatsApp** — message the customer a summary.
- **Save** — store the document (a new estimate becomes a job), the customer and any new services. `⌘S`
- **Download .docx** — write the Word file.
- **Print** — print the preview directly (A4). `⌘P`

(`Ctrl` instead of `⌘` on Windows.)

Work in progress is kept in the browser, so a refresh will not lose it. Use
**Save** to keep something permanently.

## Different document layouts

The estimates in circulation don't all share one table. Some use five grid
columns with `Serial` / `Rate / unit` / `Cost`; others use eight with a leading
spacer column and `Sl.` / `Units` / `Cost Per Day`, and label the header fields
`Booked by` and `Venue` rather than `Contact` and `Payment`.

Nothing is hard-coded to one shape. Opening a document works out its layout from
the file itself — which row is the column header, which position holds which
field, the grid widths, the headings and the labels — and downloading it again
reproduces that same layout. A document you opened comes back out looking like
itself, not like some other template. New documents use the five-column layout.

Three details worth knowing:

- **Multi-line cells are preserved.** Descriptions that run to several lines,
  with their counts stacked alongside in the units column, keep their line
  breaks; both fields are editable as multi-line boxes.
- **Stacked figures are added up.** Where a Cost cell lists several amounts
  (`4,000.00  3,200.00  2,400.00  3,000.00`), the line's cost is their sum —
  which is how the printed documents read. The line keeps that exact total, and
  the original text stays in the units column.
- **Font sizes come from the file too.** The documents disagree here as well:
  one sets 12pt line items and an 18pt grand total, another 11pt and 15pt. Each
  is read and reproduced rather than assumed.

## The preview and printing

The preview is a true A4 sheet — 210 × 297mm, 1in margins, the letterhead and
footer bands 12.49mm in from the top and bottom edges, the table at its real
width, Calibri at the document's own point sizes. It scales down to fit the
pane; the measurements underneath stay full size.

When a document runs past one sheet, a dashed marker shows where the next page
begins, and the bar above reports the page count.

**Print** (or ⌘P) prints the document and nothing else — no form, no toolbar, no
other tab — at true A4 with the table shading intact, whichever tab happens to
be open.

### If the preview wraps differently from Word

These documents are typeset in **Calibri**. If it isn't installed, the preview
falls back to a wider face and wraps sooner than Word does — a heading like
"Serial" may split across two lines. The bar above the preview says so when this
is happening.

**The `.docx` is unaffected.** It names the font rather than embedding metrics,
so Word renders it correctly wherever it is opened. This only affects what you
see on screen.

To make the preview exact, install a metric-compatible copy of Calibri:

```bash
brew install --cask font-carlito
```

## How the Word file stays identical

Generation reuses `template/base.docx` as the skeleton and replaces only the
estimate table inside it. Everything else — the letterhead image, the footer
band, fonts, theme, page setup, the `Medium Grid 1 Accent 5` table style — is
carried across untouched, so output is indistinguishable from a hand-edited
original.

To change the letterhead, bank details, or any other fixed part of the
stationery, edit `template/base.docx` in Word and save it back in place. Update
`public/assets/letterhead.jpg` and `footer.jpg` to match if you want the on-screen
preview to follow.

## Layout

```
server.js              HTTP server and JSON API
build.js               builds dist/Estimate Builder.app
lib/zip.js             minimal ZIP reader/writer (a .docx is a ZIP)
lib/docx.js            reads and writes the estimate table
lib/calc.js            totals, proportional scaling, payments, UPI links, formatting
lib/qr.js              QR encoder (ISO/IEC 18004), shared with the browser
public/                the interface
template/base.docx     the stationery every generated file is built from
data/                  inventory, customers, vendors, accounts, estimates
scripts/               qr verification (not part of the running app)
samples/               the three estimates this was built and tested against
dist/                  the built app (recreated by build.js)
```

## Speed

The two things done constantly are typing and exporting, so both were measured
and fixed rather than guessed at:

| | before | after |
|---|---|---|
| Per keystroke in the editor | 15.5 ms | 0.22 ms |
| Redrawing the preview | 12.7 ms | 1.9 ms |
| Redrawing the line items | 32.1 ms | 2.1 ms |
| Writing a `.docx` | 22.4 ms | 2.3 ms |

Typing used to rebuild the entire preview on every character. Now the totals
update immediately — they're what you watch — and the document redraw is
coalesced onto the next frame, so a burst of typing redraws once instead of once
per key. Export used to re-compress the unchanged parts of the file every time,
which for two 185KB letterhead images was nearly all of the work; those are
compressed once and reused, and only the table is rebuilt.

`data/` is plain JSON — back it up by copying the folder.

`lib/calc.js` is served to the browser as well as required by the server, so the
figures on screen and the figures in the document are produced by the same code.

## A note on the sample documents

`samples/` holds the three documents this was built and tested against.

The two AMM invoices reconcile exactly: their line items sum to the `3,69,300.00`
they print, and the professional charges and grand total follow.

The Spartan estimate does not. Its stated Total of `1,61,000.00` is 15,000 more
than its line items add up to (`1,46,000.00`), and the professional charges and
grand total were calculated from the inflated figure. Opening it here
recalculates honestly, so the totals will differ from the printed original. That
is the arithmetic being corrected, not lost data — all 18 line items import
unchanged.

## Web edition (Firebase)

The same app, online at **https://ceo-estimate-builder.web.app** (Firebase project
`ceo-estimate-builder`). It needs no server: the app's logic (`lib/api.js`, the
same code the local app runs) and the Word-file code run in the browser, and
the data is kept in Cloud Firestore (Mumbai) — one document per job, plus
customers, vendors, inventory and UPI accounts.

**Signing in** is by email and password. Only the emails listed in
`firestore.rules` can read or change anything (currently `send2ceo@gmail.com`).
Add people in the Firebase console → Authentication → Users → Add user, then
add their email to `firestore.rules` and run `firebase deploy`.

**Updating it** after changing the app:

```
node build-web.js
firebase deploy
```

**Moving data across**: on the local app, Backup → Download a backup; on the
web app, Backup → Restore from a backup. Restores in the web edition keep what
was there before in the database's `backups` collection.

Word files made by the web edition are stored uncompressed (about 1 MB rather
than 500 KB); Word, Pages and Google Docs open them the same.

## Checking it works

```bash
npm test
```

Runs the automated checks in `test/` (money maths, the job workflow, Word files written and read back, every API route, the page wiring and the database rules). Uses Node's built-in test runner — nothing to install. Real estimates in `samples/` are round-tripped when that folder is present.
