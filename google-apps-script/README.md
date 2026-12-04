# Google Sheets versions (Apps Script)

## Strain collection (`strain-collection/`)
1. Make a Google Sheet and open **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with [`strain-collection/Code.gs`](strain-collection/Code.gs).
3. Add four HTML files (**+ → HTML**, name them without `.html`): `AddNewStrain`, `AddExternalStrain`,
   `OrderStrain`, `Styles`, and paste each file's contents.
4. At the top of `Code.gs`, set `backupsFolderId` (a Drive folder for backups), `labCode`,
   `alleleCode`, `labName` and, optionally, `orderSheetUrl` (the ordering sheet's address).
5. Save, reload the sheet, and run **🪱 Worm collection 🪱 → Set up blank collection sheets**.
   Approve the permissions (Advanced → Go to … (unsafe) → Allow: it's your own script).
6. Run **🪱 Worm collection 🪱 → Turn on weekly backups** (a copy every Sunday around 2 AM).
   If you had the old nightly backup, this replaces it.

Updating from an earlier version: paste the new `Code.gs`, `AddNewStrain` and `AddExternalStrain`,
reload, and run **Format the sheets** once. It adds the **Genotyping primers** column at the end
(column L, after # of vials), so no existing column moves, and lines up the link columns of old
requests on the Requests sheet.

Menu: create a new strain, add an existing strain (CGC lookup, prefixes for other labs), request the
selected strain, order a strain, set who gets request emails, sort newest / oldest first, backup
(now and weekly), format.

## Ordering (`ordering/`)
1. Make a **separate** Google Sheet, open **Extensions → Apps Script**.
2. Paste [`ordering/Code.gs`](ordering/Code.gs), and add the HTML files `OrderForm` and `Styles`.
3. At the top of `Code.gs`, set `labName`, `strainSheetUrl` (your strain collection's address) and
   `oligoSheetUrl` (your oligo collection's address). `plasmidSheetUrl` is optional.
4. Reload and run **🧾 Lab orders 🧾 → Set up the order sheets**. Run it from the account that
   should send the status emails.
5. On the **Settings** tab, list your grants (with budgets) and the people who place orders, or use
   **Set who gets new-order emails**.

Flow: *Request an order* → orderers are emailed → mark the row **Ordered** (menu or Status dropdown)
→ the requester is emailed → **Received** → emailed again. The **Analysis** tab updates itself.

## Plasmid collection (`plasmid-collection/`)
1. Make a **separate** Google Sheet, open **Extensions → Apps Script**.
2. Paste [`plasmid-collection/Code.gs`](plasmid-collection/Code.gs), and add the HTML files
   `AddPlasmid`, `AddFiles`, `OrderPlasmid` and `Styles`.
3. At the top of `Code.gs`, set `labName`, `plasmidPrefix` (e.g. `pABC`), `firstPlasmidNumber`,
   `backupsFolderId` and, optionally, `orderSheetUrl` and `plasmidFilesFolderId` (where uploaded
   maps and sequencing files go; empty = a "Plasmid files" folder next to the sheet).
4. Reload and run **🧫 Plasmid collection 🧫 → Set up a blank plasmid sheet**, then
   **Turn on weekly backups**.

Columns: Name, Created by, Backbone, Abx resistance, Frozen box, Description, Plasmid file, Seq file.
The add form fills in the next free name (prefix + number), which you can change. Add an **Order**
column yourself if you want each order linked on the plasmid's row.

Order emails go to the people chosen with **Set who gets order emails** (or, if nobody is set,
the orderers in the order sheet's Settings tab).

Menu: add a plasmid (with map / sequencing files as Drive links or uploads), add files to the
selected plasmid later, order a plasmid (Addgene / other labs) into the ordering sheet, sort by
name, backup (now and weekly), format.

## Oligo collection (`oligo-collection/`)
1. Make a **separate** Google Sheet, open **Extensions → Apps Script**.
2. Paste [`oligo-collection/Code.gs`](oligo-collection/Code.gs), and add the HTML files `AddOligos`,
   `FindOligo`, `OrderOligos` and `Styles`.
3. At the top of `Code.gs`, set `labName`, `oligoPrefix` (lab oligos, e.g. `oABC`) and,
   optionally, `orderSheetUrl` and `backupsFolderId`.
4. Reload and run **🧬 Oligo collection 🧬 → Set up a blank oligo sheet**, then
   **Turn on weekly backups**.

Columns: Name, Created by, Gene / target, Purpose, Description, Sequence, Length, Product size, Order.
Add oligos asks, in order: created by, initials, gene / target, purpose, description, sequences
(one per line, no names needed) and product size. It warns when the initials are already used by
someone else.
Names: o + first and last initials + the next number for those initials (oSH1, oSH2...); tick
"Lab oligo" in the add form for the lab prefix (oREC1...). Initials can be typed in when two people share them. Updating from an
earlier version: paste the new `Code.gs`, `AddOligos` and `FindOligo`, reload, and run
**Format the sheet** once. It asks before deleting the old columns (Oligo #, GC %, Tm, Designed by,
Record date, Modifications, Scale, Purification, Vendor, Box location, Concentration, Notes); an
oligo without a name keeps its old Oligo # as its name. Columns you added yourself are kept.
5. To bring in an old list, paste it under the column names and run
   **Fill in length and names (after pasting oligos in)**.

Order emails go to the people chosen with **Set who gets order emails** (or, if nobody is set,
the orderers in the order sheet's Settings tab).

Menu: add oligos (paste many, preview, optional order), find an oligo (name, gene or sequence on
either strand), order the selected oligos, reverse complement, sort, backup, format.
