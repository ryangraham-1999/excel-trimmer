# Price boards, stage 1 design: a Word board from a car page
Written 6 Dec 2026 by the designer (label PB1.1 Chat), from: excel-trimmer main at 0899b3d (README, install.ps1, TrimmerKeys.bas, TrimmerSelfTest.bas read), one live car page (Dacia Duster, web number 21844695, read 6 Dec 2026), plan `/mnt/project-files/price-boards/PLAN.md` (decisions 1-10), ryan's two photos (first a car board, as described in project memory; second a real van board in Word, seen 10 Dec 2026).
NOT verified: how the site marks up a car with a SINGLE price (only a Now+Was page was read); any page other than the Duster; the van, NI and GB-registration pages; Word's behaviour (no Word in the cloud: Word code is checked only on ryan's work PC); the exact fonts and sizes of ryan's board (photos only, no .docx; sizes are estimated from the van photo); how the site shows a VAN's price (P6).

## Placeholders
| id | open point | why open | affects | settled at |
| P1 | (SETTLED 10 Dec) Test pages: ryan said to pick cars from the site myself. The site's used-cars and used-vans list pages carry the address of each car's page in their own HTML, so 7 real pages were read once each (list in 7.3) | - | step a | done |
| P2 | (SETTLED 10 Dec) Single price: the Trafic van page has `price-now` and no `price-was`. Same rule works | - | 4.2 | done |
| P3 | ryan's real fonts and sizes | no .docx yet; matched to the van photo | step b | when ryan sends the .docx; swap the constants in 4.6 |
| P4 | (SETTLED 10 Dec, ryan) The name line is the short description line the page shows under "Nationwide delivery available", with the trim list of 4.2b applied (ryan: "Safety, Stop start and New all get trimmed"). When the page has none, the car STILL gets a board: the name is built from the page's make, model and variant by 4.2a, then the same trim list, and the car is listed as a notice, "name taken from the page title: check it" | - | 4.2, 4.2a, 4.2b, 4.5 | done |
| P5 | (SETTLED 10 Dec, ryan) "Delivery miles" is printed when the mileage is less than 20. A MISSING mileage is NOT delivery miles: the car is flagged ("mileage missing"), no board | - | 4.2, 4.5 | done |
| P6 | (SETTLED 10 Dec) Vans: the page itself writes "+ VAT" after the price value; the board prints it only when the page does | - | 4.2, 4.5 | done |
Designer choices for ryan to confirm (each is built as written unless ryan says otherwise):
- D1 (changed 10 Dec, twice) Line 2 of the board is the NAME: it says which car it is. It is the page's short description line exactly as written (P4), e.g. "DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr". No year on the board and none is read. The code never changes the case or wording of the name.
- D2 (changed) Font Calibri bold, estimated from the van photo's proportions: price 60 pt, name 36 pt (shrinks to fit, 4.6), reg line 22 pt. The photo's font looks like Segoe UI or Aptos; Calibri is chosen because it is on every work PC. Swapped when P3 is settled.
- D3 (changed) Price red RGB(255,0,0), name and reg line black, all centred left-right; A4 landscape, 1.5 cm margins; the board starts near the TOP of the page (as in the photo) with 60 pt of space above the price, not centred top-to-bottom.
- D4 New key Ctrl+Shift+B runs the board self-test. The real "make boards" key comes in stage 3.
- D5 The new modules are added to install.ps1 in THIS stage. Plan task 3.2 then only extends the self-test.
- D6 After its checks pass, the board self-test leaves its 3-board Word file open and unsaved, so ryan can print one test board.
- D7 (new) The reg is printed as the site writes it, no space ("WXZ2097"), as in the van photo. The earlier space ("YNZ 7776") is dropped.

## 1. What this stage is for, and what it must not do
For: two tested pieces inside the trimmer's add-in: (1) a reader that turns the HTML text of one car page into price, name, reg and mileage, and (2) a Word maker that turns a list of those into one landscape file, a page per car, like ryan's board.
Must not: fetch anything from the internet (stage 2), read Excel cells (stage 3), change Trimmer.bas or how the trimmer or Ctrl+Shift+T/Y behave, save any file, guess a missing field, or tidy the name.

## 2. Vocabulary
- car page: one Shelbourne car detail page (a long HTML text).
- reading: the five fields read from one car page, or the reasons it could not be read.
- board: one printed page for one car.
- board lines: the three lines on a board: price line, name line, reg line.
- extract: a car page cut down to only the markup that holds the five fields (what is committed as a test page).
- fixture: an extract plus the expected reading and expected board lines.
Use these words in code comments, README and reports.

## 3. Pieces (all new files, repo top level, same style as the trimmer: Option Explicit, ASCII only)
- `PriceBoardReader.bas`: `Public Type CarReading` (Price, VatNote, Name, Notice, Reg, Mileage, all String; Notice is "" or the name notice; VatNote is "+ VAT" or empty) and `Public Function ReadCarPage(ByVal html As String, ByRef car As CarReading) As String` (returns "" when all five fields were read, else one sentence naming each problem; on a problem the fields are cleared).
- `PriceBoardLayout.bas`: `BoardLines`, and the layout constants (D2/D3). No Word code. Testable in LibreOffice.
- `PriceBoardWord.bas`: `Public Function MakeBoardDocument(cars() As CarReading, ByVal count As Long, ByRef problem As String) As Object` (late-bound Word: `As Object`, `CreateObject("Word.Application")`, numeric constants written out with a comment naming each). Returns the open, unsaved document or Nothing with `problem` set.
- `PriceBoardSelfTest.bas`: `RunBoardSelfTest` (the Ctrl+Shift+B key), plus `BoardSelfTestResult(includeCanary)` which the LibreOffice runner calls.
- `PriceBoardTestData.bas`: GENERATED from `fixtures/` by `tools/make-fixtures.py` (never edit by hand). `FixtureCount`, `FixtureName(i)`, `FixtureHtml(i)`, `FixtureExpected(i)`.
- `fixtures/<name>.html` (an extract) and `fixtures/<name>.expected` (7.2).
- `tools/make-fixtures.py`, `tools/run-board-tests.sh` (LibreOffice runner, section 6).
- Edits: `TrimmerKeys.bas` (key Ctrl+Shift+B, in Auto_Open and Auto_Close), `install.ps1` (module list), `README.md` (section "Price boards").

## 4. The design
### 4.1 Reading the page: method
Plain `InStr`/`Mid$` text search only. No regular expressions, no `CreateObject` in the reader (so it runs unchanged under Excel and LibreOffice). Helper `Between(html, startText, endText, fromPos)` returns the text between the first `startText` found at or after `fromPos` and the next `endText`, or a sentinel meaning "not found". Every field is looked for inside its own marker, never anywhere in the page.
Clean-up for every text read: decode `&amp; &quot; &#39; &#x27; &lt; &gt; &nbsp; &pound;`, remove any tags still inside, turn runs of whitespace into one space, trim.

### 4.2 The five fields (markup seen on the Duster page, 6 Dec 2026)
| field | where | Duster page gives |
| name | the text of the first `<p>` inside `<div class="description module`, up to `</p>`, then the trim list of 4.2b. If there is no such block: the fallback of 4.2a (which also ends with 4.2b) | DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr |
| price | `class="value">` text inside `<div class="price-now">`, kept exactly as the site writes it (the pound sign, commas, any pence). VatNote = "+ VAT" if the text between that value's `</span>` and the closing `</div>` contains "+ VAT" (seen on every van page: `<span class="value">£29,154</span> + VAT`) | £7,995 |
| reg | the first `class="value__field">` after `<span class="label">Registration</span>`, upper-cased, spaces removed | FSZ7417 |
| mileage | the first `class="value__field">` after `statistic-mileage`, digits and commas only, kept with its commas. EMPTY is a problem, "mileage" not found (Dacia Spring page 21905663 has an empty field: real example) | 71,136 |
Rules:
1. name must not be empty (after the fallback of 4.2a). price must start with the pound sign and contain a digit. mileage must be digits (with optional commas). reg must be 2 to 8 letters/digits. A field that fails its rule is "not found", never repaired.
2. Cross-check: the page's body tag has a class `reg-<REG>` (`reg-FSZ7417`). If it exists and differs from the reg field, the reading fails with "reg on page does not match the page tag". If the tag is missing the reading still passes (the field stands alone).
3. The Was price is never read.
4. A car with no `price-now` block: P2. Until P2 is settled the reader reports "price not found" for it. Step a must not be built until P2 has been settled and this table amended.
5. Problem text: one sentence, field names in the order price, name, reg, mileage, e.g. "Could not read: price, mileage." Never partial boards: a car with any problem produces no board (stage 3 lists it).

### 4.2a Name fallback: trimming the page title (when there is no description line)
Take make, model and variant from the title `<h3>` (spans `make`, `model`, `variant`). If any of the three is missing, the name is "not found". Otherwise:
1. Start from the variant text.
2. Remove every bracketed group, brackets included: `(s/s)`, `(114 ps)`.
3. Remove `Euro` followed by one digit (`Euro 6`), any case.
4. Remove these whole words, any case: Petrol, Diesel, Electric, Hybrid, Manual, SUV, Hatchback, Estate, Saloon, MPV, Coupe, Convertible. Everything else stays, including Auto, Van, 5dr, Bi-Fuel and the engine and trim words.
5. Join what is left with single spaces, put the make and the model in CAPITALS in front (single spaces), then apply the trim list of 4.2b.
6. Notice = "name taken from the page title: check it".
This trims, it never invents words: the result is always the site's own words in the site's order. It is not the same wording ryan's own boards use (for example the description line has the engine power that the title lacks), which is why the description line is preferred and the notice is shown.
Worked examples (real pages, 10 Dec):
| make, model | variant (site) | trimmed name |
| Nissan Juke (no description line) | 1.0 DIG-T Tekna SUV 5dr Petrol Manual Euro 6 (s/s) (114 ps) | NISSAN JUKE 1.0 DIG-T Tekna 5dr |
| Renault Clio | 1.0 TCe Iconic Hatchback 5dr Petrol Manual Euro 6 (s/s) (100 ps) | RENAULT CLIO 1.0 TCe Iconic 5dr |
| Ford Kuga | 2.0 TDCi Titanium SUV 5dr Diesel Manual Euro 6 (s/s) (150 ps) | FORD KUGA 2.0 TDCi Titanium 5dr |
| Ford Transit Custom | 2.0 300 EcoBlue Limited Panel Van 5dr Diesel Auto L2 H1 Euro 6 (s/s) (136 ps) | FORD TRANSIT CUSTOM 2.0 300 EcoBlue Limited Panel Van 5dr Auto L2 H1 |
| Renault Trafic | 2.0 dCi Blue LL30 Extra Sport Crew Van Double Cab 6dr Diesel Manual L2 H1 Euro 6 (s/s) (150 ps) | RENAULT TRAFIC 2.0 dCi Blue LL30 Extra Sport Crew Van Double Cab 6dr L2 H1 |
(The last two are shown for the rule only: those pages have a description line, which wins.) The step a check runs the rule on every fixture's title, not only on the pages that lack a description, and compares with these expected texts, so the rule is tested on 7 titles.

### 4.2b Trim list (applies to the name from the description line AND to the fallback name)
Remove these, whole words only, any case: `Safety`, `New`, and every spelling of stop-start: `Stop Start`, `Stop/Start`, `Stop-Start`, `S/S`. A bracket or square-bracket group that holds only one of these goes with it (`[Safety]`, `(s/s)`, `(Stop/Start)`); brackets holding anything else stay in the description line. Then turn runs of spaces into one and trim the ends. Nothing else is changed, and the case of the remaining words is left as written.
Examples: `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport [Safety] Crew Van` -> `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van` (exactly ryan's own board); `RENAULT CLIO New 1.0 TCe Stop Start` -> `RENAULT CLIO 1.0 TCe`; `DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr` is unchanged; `Newton Safety-Plus` is unchanged (not whole words).
Known effect: in the fallback, a variant that starts with the model again after "New" (the Duster title says "New Duster Prestige ...") becomes `DACIA DUSTER Duster Prestige ...`. That is the site's words minus ryan's trimmed word; it is a fallback with a notice, so it is not repaired.

### 4.3 Worked example 1 (real): the Duster extract
Input extract holds the description block, the price block (Now £7,995, Was £8,895, EUR guide €9,582), "Registration" row FSZ7417, mileage statistic 71,136, body tag `reg-FSZ7417`.
Reading: Price `£7,995`, VatNote empty, Name `DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr` (nothing on the 4.2b list in it), Reg `FSZ7417`, Mileage `71,136`. Not £8,895, not €9,582.
Board lines (D1, D7): `£7,995` / `DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr` / `FSZ7417        71,136 Miles`.

### 4.4 Worked example 2 (real: the Renault Trafic van page, web number 21631548)
Price `£29,154`, VatNote `+ VAT`, description line `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport [Safety] Crew Van` trimmed to name `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van`, reg `UXZ7703`, mileage `26,125`. Board lines: `£29,154 + VAT` / `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van` / `UXZ7703        26,125 Miles`. (ryan's own board for another van reads `£26,995 + VAT` / `RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van` / `WXZ2097        Delivery miles`.)
Worked example 3 (real, fallback): Nissan Juke 20900623 has no description block: Name `NISSAN JUKE 1.0 DIG-T Tekna 5dr`, Notice `name taken from the page title: check it`, board lines `£10,987` / `NISSAN JUKE 1.0 DIG-T Tekna 5dr` / `MJ22GKX        41,193 Miles`. Worked example 4 (real, fails on purpose): Dacia Spring 21905663 has an empty mileage: `Could not read: mileage.`

### 4.5 Board lines
`BoardLines(car, line1, line2, line3)`: line1 = Price, followed by " + VAT" when VatNote is set; line2 = Name exactly as read (D1); line3 = Reg exactly as read & eight spaces & mileage text, where mileage text = Mileage & " Miles", or "Delivery miles" when the mileage number is less than 20 (P5; 20 prints "20 Miles"; 0 prints "Delivery miles"). The year is neither read nor printed.

### 4.6 The Word file
Page: A4 (paper size 7), landscape (orientation 1), margins 1.5 cm (42.5 pt). One section per car (section break, next page = 2), each section top-aligned (0). Three paragraphs per section, centred (1), bold, Calibri, 60 pt space before the first only, 6 pt after the first two:
| paragraph | text | size | colour |
| price | line1 | 60 pt | red 255,0,0 |
| name | line2 | 36 pt, then fitted | black |
| reg | line3 | 22 pt | black |
Fit rule: after a board is added, if its section runs onto a second page, lower the NAME size by 2 pt (36, 34, ... 20) until the section is one page. If it is still two pages at 20 pt, the board stays at 20 pt and the problem text says "<reg>: name too long to fit one page at 20 pt" (a flag, not an error; the file is still made). Price and reg lines never shrink.
Extremes worked through: the name at 36 pt wraps after about 35 characters (as in the van photo, two lines); a 120-character name at 20 pt is about 3 lines (about 80 pt); price 70 pt + 60 pt space + name 80 + reg 30 = about 250 pt of the 510 pt usable height, so 20 pt always fits for names up to about 300 characters; a longer one is flagged. Cost: up to 9 repaginations per car, so a 50-car run is up to 450. Step b measures the seconds for 3 and for 50 boards on ryan's PC and reports them (not guessed); if 50 boards takes over 30 s the fit must be reworked before stage 3 (ryan's decision).
The code sets the constants in one block at the top of PriceBoardLayout.bas so P3 is a swap.
Word is started with `CreateObject("Word.Application")`, made visible, and the new document is left open. If Word cannot be started: `problem` = "Word could not be started." and nothing else happens. Nothing is saved; the document is never closed by this code except in the self-test canary run.

## 5. Changes this stage is allowed to make elsewhere
Only: `TrimmerKeys.bas` (add KEY_BOARDTEST = "^+B" and its two OnKey lines, inside the existing error handling), `install.ps1` (five new names added to `$modules`; its header comment says "five trimmer modules", update it), `README.md`. Trimmer.bas, TrimmerSelfTest.bas, TrimmerTestData.bas, TrimmerWatch.cls, selftest.ps1 stay byte-for-byte as they are.

## 6. Checks of the new thing itself
All reading and layout checks run in LibreOffice (VBA mode) with `tools/run-board-tests.sh`, the same method as the trimmer's SB.3 (project memory `libreoffice-vba-cloud`). The script prints ONE summary line `BOARDS PASS n/n` or `BOARDS FAIL k of n` plus up to 5 failing lines.
| check | what it does | proof it can fail |
| reader on every fixture | reading equals the fixture's expected five fields, or the expected problem text | the canary fixture's expected text is wrong on purpose and must be reported as a failure (runner run with the canary on) |
| reader on a damaged page | for each real fixture, 5 copies each with one field's markup removed: expected "Could not read: <that field>." and nothing guessed | the canary run |
| reg tag mismatch | one fixture with its `reg-` tag changed: expected the mismatch problem | same |
| BoardLines | each fixture's expected lines | same |
| Word build (on ryan's PC only, key Ctrl+Shift+B) | builds 3 boards from the first 3 fixtures' EXPECTED readings (not from the reader), then reads the document back: section count = 3, page count = 3, each paragraph's text equals the expected line, its colour and bold and size equal the table in 4.6, orientation landscape | the canary run (key not bound; called from `RunBoardSelfTestWithCanary`) builds a document with the price colour set to blue and must report a colour failure |
The Word build check is the only check that cannot run in the cloud: say so in the stage log. The reader and layout checks must also run in GitHub CI (D7 below).
CI: add `.github/workflows/boards.yml` that installs LibreOffice on ubuntu-latest and runs `tools/run-board-tests.sh` on every push and pull request. excel-trimmer is a public repo, so Actions minutes are free. Run CI first, locally only if CI is unavailable.

## 7. Fixtures
### 7.1 Taking an extract
The builder reads each page ryan lists (P1) ONCE, and keeps only these pieces, in their original order and markup: the `<body class="...">` open tag (only its `reg-XXXXXXX` class kept), the `<div class="description module` block, the `<div class="price module ...">` block with its `price-now` and `price-was` divs, the `Registration` row, the `statistic-mileage` block. Everything else, including images, the EUR price and any dealer details, is dropped. Do not commit a whole page. Name files `fixtures/<short-name>.html`, e.g. `duster-now-was.html`.
### 7.2 The expected file
One `key=value` per line: `price`, `name`, `reg`, `mileage`, `line1`, `line2`, `line3`, or `problem=` for a page that must fail. The expected values are typed from the live page by the builder, not produced by running the reader.
### 7.3 The set: 7 real pages (all read once each on 10 Dec 2026; web number, what it covers)
| web number | page | covers |
| 21844695 | Dacia Duster, used-cars | Now+Was, NI-style reg FSZ7417 |
| 21631548 | Renault Trafic, used-vans | single price, "+ VAT", NI-style reg UXZ7703 |
| 21748932 | Ford Transit Custom, used-vans | Now+Was with "+ VAT" on both, GB reg RX24CWU, year "2024(24)" |
| 20900623 | Nissan Juke, used-cars | Now+Was, GB reg MJ22GKX, NO description line (fallback name + notice) |
| 21854955 | Renault Clio, used-cars | Now+Was, NI-style reg RGZ7322 |
| 21905663 | Dacia Spring cargo, used-cars | empty mileage (must fail "mileage"), reg field "128211", "+ VAT" |
| 21882022 | Ford Kuga, used-cars | Now+Was, NI-style reg LGZ7997 |
Addresses: the builder takes each page's address from the site's own used-cars / used-vans list page HTML (it holds a `"url":` for each car); never guess an address. If a page no longer exists, replace it with another car from the same list page that covers the same thing. The damaged copies and the tag-mismatch copy are made BY `make-fixtures.py` from these real extracts.

## 8. Build order (one step = one session)
a. Fixtures, generator and reader. Waits on: ryan's yes to start (and his word on "[Safety]", P4).
   Does: take the extracts (7.1), write the expected files, `make-fixtures.py` -> `PriceBoardTestData.bas`, `PriceBoardReader.bas`, the reader and damaged-page checks in `run-board-tests.sh`, with canary.
   Done when: `run-board-tests.sh` prints `BOARDS PASS n/n` for the reader checks and `BOARDS FAIL` (canary reported) when run with the canary on. Adding a fixture file and re-running the generator picks it up with no code change.
   Reads: 1, 2, 3, 4.1, 4.2, 4.3, 6, 7.
b. Layout and Word maker, self-test, key. Waits on: nothing (P3 constants as in D2/D3).
   Does: `PriceBoardLayout.bas` (+ BoardLines checks in the runner), `PriceBoardWord.bas`, `PriceBoardSelfTest.bas`, key in `TrimmerKeys.bas`.
   Done when: runner passes with the BoardLines checks (and fails with the canary); the Word build check code is written and its canary builds a blue-price document in a dry compile (LibreOffice cannot run Word: the runner proves only that the module compiles and that every constant in 4.6 appears once, in PriceBoardLayout.bas). Measure and report the fit cost question of 4.6 as "not measured, needs Word" for ryan's PC run.
   Reads: 1, 2, 3, 4.4, 4.5, 4.6, 6.
c. Install, README, CI, full check and stage log.
   Does: install.ps1 module list; README section "Price boards" (key Ctrl+Shift+B, what the box says, what to do); `.github/workflows/boards.yml`; run CI; stage log entry in the PR description and `designs/price-boards-stage-1.md` "Stage log" section.
   Done when: CI green; the install line downloads all the new modules (check each raw file URL answers 200 after merge: ryan merges, not the builder); a script `tools/check-install-list.sh` confirms every `PriceBoard*.bas` in the repo appears in install.ps1's `$modules` and every name in `$modules` exists as a file.
   Reads: 5, 6, 8, README.md, install.ps1.
STOP after c: ryan updates with the install line, presses Ctrl+Shift+B, prints one board and tells the coordinator whether it looks right; ryan's yes, then stage 2 is designed.

## 9. What happens to existing work
Nothing is replaced or removed. The trimmer's keys and self-test are untouched. Step b confirms with `git diff --stat` that only the files named in section 5 changed, plus new files.

## 10. Do not
- Do not build the reader around the Duster page and call it general: test it on all the fixtures, including pages with a single price, a van and an NI reg, and on the damaged copies. Ask of each rule "would this still hold on any other car page?"
- Do not read a field from anywhere except its own marker (for example the first `£` in the page, or the page title).
- Do not read or print the Was price, and do not fall back to it when the Now price is missing.
- Do not fill a missing field with a default, an empty string board or "N/A".
- Do not tidy, shorten, re-case or re-word the description line beyond the 4.2b trim list (and no other words: ryan named only Safety, Stop start and New). Use the 4.2a fallback ONLY when the description block is absent, never as a shortcut, and never invent words that are not on the page.
- Do not use `VBScript.RegExp`, `MSXML`, `WinHttp` or any internet call in this stage.
- Do not commit a full car page, an image, a phone number, an email or a dealer address.
- Do not edit Trimmer.bas, TrimmerSelfTest.bas, TrimmerTestData.bas or selftest.ps1.
- Do not hand-edit `PriceBoardTestData.bas`.
- Do not make the self-test compare the Word file with values worked out by the same code that made it: expected texts come from the fixtures.
- Do not save the Word file anywhere, and do not close it after the self-test passes.
- Do not start step b in step a's session, or start stage 2.

## 11. For ryan to decide afterwards
D1 to D7 if he disagrees; the fit time for 50 boards; P3 when he has the .docx; whether the board looks right when printed.

## Rules for every session in this build (about a page, standing)
Roles: ryan decides; the designer writes designs and briefs; the builder builds one step, flags flaws, does not design. One step per session: read only this file's step and the sections its "Reads" line names, then stop. Checks print a summary line plus failures; never print whole files or logs; search before reading. Never make a choice that changes what a result means: stop and ask ryan with numbered plain-words questions, last option "Something else (I'll type it)". Branch `claude/project-thread-zdpm95` (or a new `claude/` branch), open a pull request into main, do not merge without ryan's yes in words. Only read car pages ryan lists, one read each.

## Stage log
(filled in by the builder; newest first)

### PB1 step c Code - install, README, CI, stage log - 2026-12-10 UTC
Built:    install.ps1 lists the five new modules (PriceBoardReader, PriceBoardLayout, PriceBoardWord, PriceBoardSelfTest, PriceBoardTestData); README section "Price boards"; tools/check-install-list.sh; .github/workflows/boards.yml (LibreOffice on ubuntu-latest: install list check, run-board-tests.sh, canary must fail).
Results:  tools/check-install-list.sh -> INSTALL LIST PASS 10 modules (removing PriceBoardWord.bas from the list on purpose gave INSTALL LIST FAIL 1 problem(s), then restored). tools/run-board-tests.sh -> BOARDS PASS 396/396; canary -> BOARDS FAIL 3 of 398. CI result and the raw-URL 200 check after merge: see the PR.
Chosen:   the CI canary step fails the job if the canary run passes.
Skipped:  the Word build itself (needs Word; ryan presses Ctrl+Shift+B on the work PC). Raw file URLs can only answer 200 after ryan merges.
Found:    none
Decide:   ryan prints one board and says whether it looks right; fit cost for 3 and 50 boards still unmeasured (needs Word).

### PB1 step b Code - layout, Word maker, self-test, key - 2026-12-10 14:30 UTC
#### Contract - PB1 step b
Done when (verbatim): runner passes with the BoardLines checks (and fails with the canary); the Word build check code is written and its canary builds a blue-price document in a dry compile (LibreOffice cannot run Word: the runner proves only that the module compiles and that every constant in 4.6 appears once, in PriceBoardLayout.bas). Measure and report the fit cost question of 4.6 as "not measured, needs Word" for ryan's PC run.
Builds: `PriceBoardLayout.bas` (constants + `BoardLines`), `PriceBoardWord.bas` (`MakeBoardDocument`, `BuildBoardDocument`), `PriceBoardSelfTest.bas` (`BoardSelfTestResult`, `RunBoardSelfTest`, `RunBoardSelfTestWithCanary`), key `^+B` in `TrimmerKeys.bas`, BoardLines checks in `tools/BoardReaderChecks.bas`, `tools/check-board-layout.py`, runner update.
Do-not items that apply: do not compare Word with values worked out by the same code (texts come from fixtures); do not save the Word file; do not close it after a pass; no VBScript.RegExp/MSXML/WinHttp/internet; do not edit Trimmer.bas, TrimmerSelfTest.bas, TrimmerTestData.bas, selftest.ps1; do not hand-edit PriceBoardTestData.bas; no tidying of the name.
Terms: board, board lines, reading, fixture (section 2).
Out of scope: install.ps1, README, CI workflow, check-install-list.sh, stage log (step c); fetching pages, Excel cells (stages 2, 3).
Open choices left to me: see Chosen.
#### Self-audit - PB1 step b
| Design says | Where | Evidence |
| BoardLines 4.5 (price + " + VAT", name as read, reg + 8 spaces + miles; <20 Delivery miles) | PriceBoardLayout.bas BoardLines | BoardReaderChecks: 7 fixtures' line1-3, miles 0/19/20/1,234, vat on/off: runner BOARDS PASS 396/396 |
| 4.6 page, fonts, sizes, colour, spacing, fit rule | PriceBoardLayout constants; PriceBoardWord BuildBoardDocument | check-board-layout.py: each constant defined once, no literal layout values in Word/SelfTest (proved to fail: duplicate constant and literal `.Size = 22` both reported) |
| Word not started -> problem "Word could not be started." | BuildBoardDocument | code only (needs Word) |
| Fit lowers name only, 36 down by 2 to 20, flag text | BuildBoardDocument | code only (needs Word) |
| Self-test builds 3 boards from fixtures' EXPECTED readings, reads back sections, pages, text, bold, size, colour | PriceBoardSelfTest BoardSelfTestResult | compiles in LibreOffice (dry compile, merged with the other modules); not run (needs Word) |
| Canary builds blue price and must fail | BoardSelfTestResult(True), RunBoardSelfTestWithCanary | compiles; not run (needs Word) |
| Key Ctrl+Shift+B | TrimmerKeys.bas KEY_BOARDTEST, Auto_Open/Auto_Close | git diff: 3 added lines |
| Syntax error in Word module is caught | runner dry compile | broke PriceBoardWord.bas on purpose: "no result from LibreOffice (compile error...)" then restored |
| Do-not: no save, no close after pass | PriceBoardSelfTest | only `doc.Close False` is under `If includeCanary` |
| Do-not: files not to edit | git diff --stat | only TrimmerKeys.bas, tools/BoardReaderChecks.bas, tools/run-board-tests.sh changed, plus new files |
| Done when | passed | `BOARDS PASS 396/396`; canary run `BOARDS FAIL 3 of 398` |
#### Note - PB1 step b
Built:       as listed in the contract.
Check:       `tools/run-board-tests.sh` -> `BOARDS PASS 396/396`; `tools/run-board-tests.sh canary` -> `BOARDS FAIL 3 of 398`. Fit cost for 3 and 50 boards: not measured, needs Word.
Chosen:      BuildBoardDocument(cars, count, problem, priceColour) is a public helper so the canary can pass blue; a non-numeric mileage (the reader never returns one) prints "<text> Miles", never "Delivery miles"; self-test strips Chr(13) and Chr(12) (section break) from paragraph text before comparing; section/paragraph text is inserted with InsertAfter before the final paragraph mark, section break inserted before it. The runner now merges the Word and self-test modules into the LibreOffice compile and adds `tools/check-board-layout.py` to the summary line.
Next needs:  step c adds all five new modules plus PriceBoardTestData.bas to install.ps1 (the self-test calls FixtureExpected, FixtureName, RealFixtureCount). Word-only code (BuildBoardDocument paragraph indexing after a section break, Repaginate/ComputeStatistics fit loop) is untested until ryan presses Ctrl+Shift+B.
Found:       none

### PB1 step a Code - fixtures, generator and reader - 2026-12-10 13:41 UTC
#### Contract - PB1 step a
Done when (verbatim): `run-board-tests.sh` prints `BOARDS PASS n/n` for the reader checks and `BOARDS FAIL` (canary reported) when run with the canary on. Adding a fixture file and re-running the generator picks it up with no code change.
Builds: `fixtures/*.html` + `*.expected` (7 real extracts), `tools/take-extract.py`, `tools/pieces.py`, `tools/make-fixtures.py` -> `PriceBoardTestData.bas`, `PriceBoardReader.bas`, `tools/run-board-tests.sh` (with `tools/lo_run.py`, `tools/BoardReaderChecks.bas`).
Do-not items that apply: no Was price; no field read outside its marker; no defaults for missing fields; name only trimmed by 4.2b; fallback 4.2a only when the description block is absent; no RegExp/MSXML/WinHttp/internet in the reader; no full page, image, phone, email or dealer address committed; Trimmer.bas, TrimmerSelfTest.bas, TrimmerTestData.bas, selftest.ps1 untouched; PriceBoardTestData.bas never hand-edited; no step b or stage 2 work.
Terms: car page, reading, extract, fixture (section 2).
Out of scope: PriceBoardLayout, PriceBoardWord, PriceBoardSelfTest, key, install.ps1, README, CI workflow (steps b and c).
Open choices left to me: see Chosen.
#### Self-audit - PB1 step a
| Design says | Where | Evidence |
| 7 real pages, one read each (7.3) | fixtures/ (7 files) | each page fetched once from /used-cars|vans/<web number>-x/ on 10 Dec, saved, extracts cut from the saved copy |
| Expected typed from the live page, not from the reader (7.2) | fixtures/*.expected | typed by hand from the saved pages |
| Reader 4.1/4.2: markers, rules 1-5 | PriceBoardReader.bas | `BOARDS PASS 321/321` |
| Name fallback 4.2a tested on every fixture title (7 titles) | NameFromTitle, `titlename=` keys | 7 "title name (4.2a)" checks pass |
| Trim list 4.2b incl. `Newton Safety-Plus` unchanged | TrimName | 13 trim checks pass |
| Damaged copies: 5 per real fixture + 1 tag mismatch | make-fixtures.py | 43 entries |
| Never falls back to Was | ReadPrice | the no-price copies of the 5 pages that have a Was price expect "Could not read: price."; mutation (reader reading price-was) gave `BOARDS FAIL 57 of 321` |
| Check can fail (canary) | BoardReaderChecksCanary | `BOARDS FAIL 1 of 322` / `FAIL CANARY (wrong on purpose)` |
| Extra proof: removing "safety" from the trim list | mutation | `BOARDS FAIL 3 of 321` |
| New fixture picked up with no code change | tools/make-fixtures.py | copied a fixture+expected, re-ran: `BOARDS PASS 364/364`; removed it: 321/321 |
| Do-not items | not done | `git status`: only new files plus designs/ (from PR #12); no Was read; reader has no CreateObject |
| Done when | passed | `BOARDS PASS 321/321`; with canary `BOARDS FAIL 1 of 322` |
#### Note - PB1 step a
Built: as in the contract. The reader is only run in LibreOffice here; it has NOT been run in Excel.
Check: `tools/run-board-tests.sh` -> `BOARDS PASS 321/321`; `tools/run-board-tests.sh canary` -> `BOARDS FAIL 1 of 322`. Run locally in the cloud session (LibreOffice 24.2). CI workflow is step c.
Chosen: (1) extracts also keep the title `<h3>` (7.1 does not list it, but 4.2a needs it). (2) Extra expected keys: `vatnote`, `notice`, `titlename`. (3) Mismatch problem text: `Could not read: reg on page does not match the page tag.` (a mismatch counts as the reg item). (4) The 5 damaged copies: price-now removed; description removed (fallback + notice); description and title removed ("name"); Registration row removed; mileage block removed. Their expected text is composed by make-fixtures.py from the hand-typed expected of the real page; they are stored as cuts of the real extract to keep the module small. (5) A description block with an empty paragraph also falls back to the title. (6) Checks live in `tools/BoardReaderChecks.bas` (LibreOffice only, not installed).
Next needs: the LibreOffice runner joins the checks onto PriceBoardReader.bas (LibreOffice cannot see a Type from another module) and, in its test copy only, renames the Type member Name to CarName (LibreOffice cannot compile a Type member called Name; Excel can). Step b's runner must do the same for any module that uses CarReading.
Found: (1) Design 7.3 says the Juke page 20900623 has NO description line; on 10 Dec 13:3x UTC it has one ("Nissan Juke 1.0 DiG-T 114 Tekna 5dr"), so its real fixture expects that name and no notice. The fallback is tested on the "[no-description]" copy of every page instead. (2) Design 3 says the reader runs unchanged in LibreOffice: not true for the member `Name` (see Next needs); the test copy differs from the shipped file by that one identifier. (3) "Stop & Start" was not on the 4.2b list; ryan said on 10 Dec it is trimmed, so it is now (with 4 new checks; run is `BOARDS PASS 325/325`). "StopStart" is still not trimmed.

## Amendments
(dated notes)


Amendment 10 Dec 2026: ryan's van photo and answers. Why: the real board has no year, shows the make and model in capitals before the variant, prints the reg without a space, "+ VAT" after a van price, and "Delivery miles" for a new van; fonts are not Arial. Change: D1, D2, D3, D7, sections 4.2, 4.4, 4.5, 4.6 as above; FormatReg removed; P4 to P6 added. Effect: nothing built yet; briefs not yet written.

Amendment 10 Dec 2026 (second): ryan said to pick test cars from the site. Read the used-cars and used-vans list pages once each (they carry car page addresses in their own HTML) and 6 more car pages once each. Findings: vans write "+ VAT" after the price; a single-price page has only `price-now`; year can be "2022(22)" or missing so it is no longer read; empty mileage on new stock; site variant text is long and differs from ryan's board wording (P4). Change: P1, P2, P6 settled; P4, P5 reworded; 4.2, 4.4, 4.5, 7.3 updated. Effect: nothing built yet.

Amendment 10 Dec 2026 (third): ryan: no year in the title, make in capitals; "Delivery miles" under 20 miles; price wording (such as + VAT) exactly as the website shows it. Change: P5 settled (under 20, or empty); D1 confirmed; 4.5 mileage rule. P4 (name wording, option a or b) is still open: it was asked after these answers. Effect: nothing built yet.

Amendment 10 Dec 2026 (fourth): ryan's photo and reply: the name is the page's short description line; missing mileage is flagged, never "Delivery miles" (that is for under 20 miles only). Change: CarReading now Price, VatNote, Name, Reg, Mileage; 4.2 to 4.5, 7 and P4, P5 rewritten. Effect: nothing built yet.

Amendment 10 Dec 2026 (fifth): ryan: a missing description must not cost the car its board: take the name from the site and trim it. Change: new 4.2a (trim rule, worked on 5 real titles), P4 and fixture row for the Juke, CarReading gets Notice, do-not list. Effect: nothing built yet; the end box of stage 3 will list notices as well as skipped regs.

Amendment 10 Dec 2026 (sixth): ryan: Safety, Stop start and New all get trimmed. Change: new 4.2b trim list applied to the description line and to the 4.2a fallback; P4 closed; Trafic example now equals ryan's own board. Effect: nothing built yet; step a's name checks must run 4.2b on every fixture.

- 10 Dec 2026, ryan after trying it on the work PC: font Ebrima; price 62 pt, name starts at 38 pt (fit still steps down by 2 to 20), reg and miles 20 pt. Section 4.6 values above are replaced by these; constants are in PriceBoardLayout.bas.
