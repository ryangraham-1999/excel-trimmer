# Excel trimmer

Adds a `Trimmed` tab to the Keyloop "Used Vehicle Stock" export open in Excel: only Veh Description, Reg Number, VType, Mileage, Selling Price and Disposal Method, with tick boxes and, for vans only (the word "van" in Veh Description), a **Price ex VAT** column beside Selling Price (price ÷ 1.2, to the penny), in Retail, Demo, Courtesy, Auction (and Other) blocks, each sorted by reg. The export's own sheet is never changed and nothing is saved. Column order: A blank, B Veh Description, C Reg Number, D tick, E Selling Price, F Price ex VAT, G tick box, H VType, I blank box, J Mileage, K Disposal Method. Column A is left blank, so there is room on the printed sheet for a clipboard clip (the regs list is pasted in column N).

## Install (once)
1. Open PowerShell: press the Windows key, type `PowerShell`, press Enter.
2. Paste this line (right-click pastes) and press Enter:

   `irm https://raw.githubusercontent.com/ryangraham-1999/excel-trimmer/main/install.ps1 | iex`

   Shorter line (same install, once GitHub Pages is on for this repo):

   `irm https://ryangraham-1999.github.io/excel-trimmer/i.txt | iex`

3. It prints `Trimmer: installed...`. Close every Excel window.

It builds the trimmer as an add-in in your Excel add-ins folder and switches it on. To do that it switches on Excel's "Trust access to the VBA project object model" for your Windows user, and puts it back as it was when it finishes.

## Use
1. Open the Keyloop export in Excel.
2. Press **Ctrl+Shift+T**.
3. Press **Yes** to "Trim ... ?". A box says how many vehicles went into each block: **OK**. The `Trimmed` tab is the last tab. Print or save it yourself if you want to.

## Price boards
Makes the big Word price boards (price, name, reg and mileage, one car per page, A4 landscape). So far this is the self-test: it builds 3 test boards from saved car pages so you can see the layout. It does not read live web pages yet.

1. Update first: close every Excel window, paste the install line above, press Enter, wait for `Trimmer: installed...`.
   The installer then prints "what was installed": each module and each shortcut key with OK or FAILED, and a Code ID. Any FAILED line, or a Code ID different from the one the coordinator gave you, means the update did not take: run the line again.
2. Open Excel (any workbook) and press **Ctrl+Shift+B**.
3. Word opens with 3 test boards and a box titled **Price board self-test** says `BOARDS PASS ...`. The boards are not saved. Print one to see it, then tell the coordinator whether it looks right.

**If a shortcut key does nothing:** click the **Add-ins** tab in Excel's ribbon (top). A bar called **Price boards** has a button for each action (Make price boards, Price boards since last run, Check website prices, Board self-test, Trim stock, Trimmer self-test). Or press **Alt+F8**, type `RunMakeBoards` and click **Run**.

### Make price boards from regs (Ctrl+Shift+W)
Finds each selected reg's page on the Shelbourne site, by reg only (never mileage), reads its price, name and mileage fresh, and builds ONE Word file with a page per car.

1. Update first (install line above), open Excel, **select the cells that hold the regs** (for example on the Trimmed tab).
2. Press **Ctrl+Shift+W** (or the **Make price boards** button on the Add-ins tab). The status bar shows how far it is; **Esc** stops it and keeps what it found.
3. Word opens with the boards (not saved). A box says how many were made and lists every reg it **skipped** and why: `not found` (the site does not list it), `not looked up` (stopped or the site could not be reached) or a page it could not read. Boards whose name came from the page title are listed under **Check these boards**.

How long: the very first run can take about 14 minutes, because it opens each car page once at one request a second and remembers which reg is on which page (a small file in `%APPDATA%\TrimmerPriceBoards`). After that, a reg it already knows takes about 2 seconds, and a reg for a new car only opens the new cars. The page is always read fresh, so a changed price is never missed; the file only remembers the address. Tell the coordinator the times you see.

The board price comes from the sheet: **Price ex VAT** when that cell has a number (the board then says "+ VAT"), otherwise **Selling Price**. If neither has a number the website price is used.

### Price boards since last run (Ctrl+Shift+L)
Press **Ctrl+Shift+L** on the Trimmed tab (no need to select anything: it uses every reg in the **Reg Number** column) (or the **Price boards since last run** button). It reads every car's page like Make price boards, but first a box lists the new and changed regs: **OK** makes their boards, **Cancel** stops without saving anything. The Word file only gets boards for cars that are **new** or whose **price, name or mileage changed** since the last run. The message afterwards says how many were new, changed and unchanged, lists the new and changed regs, and names any regs remembered from earlier runs that are not on the sheet now. Each run saves every car's details to `%APPDATA%\TrimmerPriceBoards\lastrun.txt` (Ctrl+Shift+W saves them too, but always makes every board). The first time there is nothing to compare with, so every board counts as new.

### Check website prices (Ctrl+Shift+P)
This check is quick: it reads the website's car and van **list pages** fresh on every run (about 35 pages, roughly 40 seconds) and takes each price from there, so every price is from that run, never remembered. It only opens a car's own page for a car it has not seen before (to learn its reg), and remembers that.

**Safety check:** a remembered reg-to-web-number link is only trusted when that car's mileage on the website's list matches the **Mileage** on your sheet. If the mileage differs (or is missing), the car's own page is opened and its reg checked; if the reg is not the one you asked for, the link is forgotten and the right car is looked for, so a price is never taken from the wrong car.Press **Ctrl+Shift+P** on the Trimmed tab (no need to select anything: it checks every reg in the **Reg Number** column) (or the **Check website prices** button). No Word file is made. Only regs that do not match are listed, in a new tab called **Price check** (then **Price check (2)** and so on). Columns: Reg, CDK price (as on the sheet, with pence), CDK price rounded (to the nearest pound), Website price, Result (how far the rounded sheet price is above or below the website's), Link (click to open that car's page). No new tab is made when everything matches. The sheet price is Price ex VAT when filled in, else Selling Price, so an ex-VAT sheet price against an inc-VAT website price is flagged: that is meant to be caught.

## Self-test (after installing or updating)
Press **Ctrl+Shift+Y** in any open workbook. A box titled **Trimmer self-test** shows a line starting `TRIMMER PASS`. It is selected: press **Ctrl+C**, **OK**, and paste it to the coordinator.

## Update
Paste the install line again, then close every Excel window. The same keys keep working.

## Remove
In Excel: **File** > **Options** > **Add-ins** > **Go...** next to Manage Excel Add-ins, untick **Excel Trimmer**, **OK**.

## If it doesn't work
- `Trimmer: your IT has switched off macro import...`: this route cannot work on this PC. Tell the coordinator.
- `Trimmer: Excel refused to load...` or `Trimmer: stopped: ...`: close every Excel window, run the install line again. If it happens again, send the coordinator the message's words.
- Ctrl+Shift+T does nothing: Excel may show a security bar for the add-in. Press **Enable Content**, or check **File** > **Options** > **Add-ins** shows **Excel Trimmer**.
