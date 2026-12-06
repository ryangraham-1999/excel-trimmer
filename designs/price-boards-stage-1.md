# Price boards, stage 1 design: a Word board from a car page
Written 6 Dec 2026 by the designer (label PB1.1 Chat), from: excel-trimmer main at 0899b3d (README, install.ps1, TrimmerKeys.bas, TrimmerSelfTest.bas read), one live car page (Dacia Duster, web number 21844695, read 6 Dec 2026), plan `/mnt/project-files/price-boards/PLAN.md` (decisions 1-10), ryan's photo as described in project memory.
NOT verified: how the site marks up a car with a SINGLE price (only a Now+Was page was read); any page other than the Duster; the van, NI and GB-registration pages; Word's behaviour (no Word in the cloud: Word code is checked only on ryan's work PC); the exact fonts, sizes and colours of ryan's board (his photo, no .docx); that "name" means the variant text only (D1).

## Placeholders
| id | open point | why open | affects | settled at |
| P1 | At least 6 real car page links from ryan: different makes, one with Now+Was, one with a single price, one van, one NI-style reg (e.g. 3 letters + 4 digits like YNZ7776) and one GB-style reg (e.g. AB12CDE) | the builder may only read pages ryan points to (plan "Permissions"); reg-to-page search is stage 2 | step a (fixtures) | PB1.2 Chat - placeholders |
| P2 | How a single-price car page marks up its price | only a Now+Was page has been read | step a (price rule 4.2) | P1 (the single-price page settles it; design amended) |
| P3 | ryan's real fonts, sizes, colours | no .docx yet; matched to the photo | step b | when ryan sends the .docx; swap the constants in 4.6 |
Designer choices for ryan to confirm (each is built as written unless ryan says otherwise):
- D1 The board "name" is the site's variant text only, without the make or model words: "2022 New Duster Prestige 1.0 tCe 100 Bi-Fuel 5dr 4x2", not "2022 Dacia Duster New Duster ...". Reason: his own board reads "2019 New Clio RS Line 1.3 TCE 130 Auto", with no "Renault Clio" in front.
- D2 Font Arial, all bold: price 160 pt, name 54 pt (shrinks to fit, 4.6), reg line 36 pt.
- D3 Price red RGB(255,0,0); name and reg line black. A4 landscape, 1.5 cm margins, each board centred left-right and top-bottom on its page.
- D4 New key Ctrl+Shift+B runs the board self-test. The real "make boards" key comes in stage 3.
- D5 The new modules are added to install.ps1 in THIS stage (the self-test key cannot work on ryan's PC otherwise). Plan task 3.2 then only extends the self-test.
- D6 After its checks pass, the board self-test leaves its 3-board Word file open and unsaved, so ryan can print one test board. Nothing is ever saved by the code.

## 1. What this stage is for, and what it must not do
For: two tested pieces inside the trimmer's add-in: (1) a reader that turns the HTML text of one car page into price, year, name, reg and mileage, and (2) a Word maker that turns a list of those into one landscape file, a page per car, like ryan's board.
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
- `PriceBoardReader.bas`: `Public Type CarReading` (Price, Year, Name, Reg, Mileage, all String) and `Public Function ReadCarPage(ByVal html As String, ByRef car As CarReading) As String` (returns "" when all five fields were read, else one sentence naming each problem; on a problem the fields are cleared).
- `PriceBoardLayout.bas`: `FormatReg`, `BoardLines`, and the layout constants (D2/D3). No Word code. Testable in LibreOffice.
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
| year | `<span class="year">` ... `</span>` inside the `<h3>` that follows `class="title module vehicle-title` | 2022 |
| name | `<span class="variant">` ... `</span>` in that same `<h3>` | New Duster Prestige 1.0 tCe 100 Bi-Fuel 5dr 4x2 |
| price | `class="value">` text inside `<div class="price-now">`, kept exactly as the site writes it (the pound sign, commas, any pence) | £7,995 |
| reg | the first `class="value__field">` after `<span class="label">Registration</span>`, upper-cased, spaces removed | FSZ7417 |
| mileage | the first `class="value__field">` after `statistic-mileage`, digits and commas only, kept with its commas | 71,136 |
Rules:
1. year must be 4 digits, 1900 to 2100. name must not be empty. price must start with the pound sign and contain a digit. mileage must be digits (with optional commas). reg must be 2 to 8 letters/digits. A field that fails its rule is "not found", never repaired.
2. Cross-check: the page's body tag has a class `reg-<REG>` (`reg-FSZ7417`). If it exists and differs from the reg field, the reading fails with "reg on page does not match the page tag". If the tag is missing the reading still passes (the field stands alone).
3. The Was price is never read.
4. A car with no `price-now` block: P2. Until P2 is settled the reader reports "price not found" for it. Step a must not be built until P2 has been settled and this table amended.
5. Problem text: one sentence, field names in the order price, year, name, reg, mileage, e.g. "Could not read: price, mileage." Never partial boards: a car with any problem produces no board (stage 3 lists it).

### 4.3 Worked example 1 (real): the Duster extract
Input extract holds the h3 (year 2022, variant above), the price block (Now £7,995, Was £8,895, EUR guide €9,582), "Registration" row FSZ7417, mileage statistic 71,136, body tag `reg-FSZ7417`.
Reading: Price `£7,995`, Year `2022`, Name `New Duster Prestige 1.0 tCe 100 Bi-Fuel 5dr 4x2`, Reg `FSZ7417`, Mileage `71,136`. Not £8,895, not €9,582.
Board lines: `£7,995` / `2022 New Duster Prestige 1.0 tCe 100 Bi-Fuel 5dr 4x2` / `FSZ 7417    71,136 Miles`.

### 4.4 Worked example 2 (from ryan's photo, not a fixture: no page exists for it)
Price `£10,795`, year 2019, name `New Clio RS Line 1.3 TCE 130 Auto`, reg `YNZ7776`, mileage `51,527` gives `£10,795` / `2019 New Clio RS Line 1.3 TCE 130 Auto` / `YNZ 7776    51,527 Miles`. (The name is what the photo shows; the site's wording for it is unverified.)

### 4.5 Board lines and the reg space
`BoardLines(car, line1, line2, line3)`: line1 = Price; line2 = Year & " " & Name; line3 = FormatReg(Reg) & four spaces & Mileage & " Miles".
`FormatReg(reg)` puts one space at the letter/digit boundary, in this order, first match wins; otherwise it returns the reg unchanged:
1. 2 letters, 2 digits, 3 letters (AB12CDE) -> `AB12 CDE`
2. 1 to 3 letters, 1 to 4 digits, nothing after (YNZ7776, FSZ7417) -> `YNZ 7776`
3. 1 letter, 1 to 3 digits, 3 letters (A123BCD) -> `A123 BCD`
4. 3 letters, 1 to 3 digits, 1 letter (ABC123D) -> `ABC 123D`
5. 1 to 4 digits, 1 to 3 letters (1234AB) -> `1234 AB`
Examples: `AB12CDE`->`AB12 CDE`; `FSZ7417`->`FSZ 7417`; `A123BCD`->`A123 BCD`; `ABC123D`->`ABC 123D`; `1234AB`->`1234 AB`; `CUZ1`->`CUZ 1`; `K1NG`->`K1NG` (no rule matches: unchanged).

### 4.6 The Word file
Page: A4 (paper size 7), landscape (orientation 1), margins 1.5 cm (42.5 pt). One section per car (section break, next page = 2), each section's vertical alignment centred (1). Three paragraphs per section, centred (1), bold, Arial, no space before, 12 pt after the first two:
| paragraph | text | size | colour |
| price | line1 | 160 pt | red 255,0,0 |
| name | line2 | 54 pt, then fitted | black |
| reg | line3 | 36 pt | black |
Fit rule: after a board is added, if its section runs onto a second page, lower the NAME size by 4 pt (54, 50, ... 30) until the section is one page. If it is still two pages at 30 pt, the board stays at 30 pt and the problem text says "<reg>: name too long to fit one page at 30 pt" (a flag, not an error; the file is still made). Price and reg lines never shrink.
Extremes worked through: a 120-character name at 30 pt is about 3 lines (about 100 pt high); price 184 pt + name 100 + reg 41 + spacing 24 = about 350 pt of the 510 pt usable height, so 30 pt always fits for names up to about 200 characters; a longer one is flagged. Cost: up to 7 repaginations per car, so a 50-car run is up to 350. Step b measures the seconds for 3 and for 50 boards and reports them (not guessed); if 50 boards takes over 30 s the fit must be reworked before stage 3 (ryan's decision).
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
| FormatReg | the 7 examples in 4.5 | same |
| BoardLines | each fixture's expected lines | same |
| Word build (on ryan's PC only, key Ctrl+Shift+B) | builds 3 boards from the first 3 fixtures' EXPECTED readings (not from the reader), then reads the document back: section count = 3, page count = 3, each paragraph's text equals the expected line, its colour and bold and size equal the table in 4.6, orientation landscape | the canary run (key not bound; called from `RunBoardSelfTestWithCanary`) builds a document with the price colour set to blue and must report a colour failure |
The Word build check is the only check that cannot run in the cloud: say so in the stage log. The reader and layout checks must also run in GitHub CI (D7 below).
CI: add `.github/workflows/boards.yml` that installs LibreOffice on ubuntu-latest and runs `tools/run-board-tests.sh` on every push and pull request. excel-trimmer is a public repo, so Actions minutes are free. Run CI first, locally only if CI is unavailable.

## 7. Fixtures
### 7.1 Taking an extract
The builder reads each page ryan lists (P1) ONCE, and keeps only these pieces, in their original order and markup: the `<body class="...">` open tag (only its `reg-XXXXXXX` class kept), the `<h3>` of the vehicle title, the `<div class="price module ...">` block with its `price-now` and `price-was` divs, the `Registration` row, the `statistic-mileage` block. Everything else, including images, the EUR price and any dealer details, is dropped. Do not commit a whole page. Name files `fixtures/<short-name>.html`, e.g. `duster-now-was.html`.
### 7.2 The expected file
One `key=value` per line: `price`, `year`, `name`, `reg`, `mileage`, `line1`, `line2`, `line3`, or `problem=` for a page that must fail. The expected values are typed from the live page by the builder, not produced by running the reader.
### 7.3 The set (at least 6 pages, from P1)
At least: a Now+Was car; a single-price car; a van; an NI-style reg; a GB-style reg; a car with an `&amp;` or `&#39;` in its name if one can be found; plus the Duster. Then the damaged copies of 6 and the tag-mismatch copy are made BY `make-fixtures.py` from the real extracts (they are variants of a real page, never a substitute for one: the real pages must be at least 6).

## 8. Build order (one step = one session)
a. Fixtures, generator and reader. Waits on: P1, P2.
   Does: take the extracts (7.1), write the expected files, `make-fixtures.py` -> `PriceBoardTestData.bas`, `PriceBoardReader.bas`, the reader and damaged-page checks in `run-board-tests.sh`, with canary.
   Done when: `run-board-tests.sh` prints `BOARDS PASS n/n` for the reader checks and `BOARDS FAIL` (canary reported) when run with the canary on. Adding a fixture file and re-running the generator picks it up with no code change.
   Reads: 1, 2, 3, 4.1, 4.2, 4.3, 6, 7.
b. Layout and Word maker, self-test, key. Waits on: nothing (P3 constants as in D2/D3).
   Does: `PriceBoardLayout.bas` (+ FormatReg and BoardLines checks in the runner), `PriceBoardWord.bas`, `PriceBoardSelfTest.bas`, key in `TrimmerKeys.bas`.
   Done when: runner passes with FormatReg and BoardLines checks (and fails with the canary); the Word build check code is written and its canary builds a blue-price document in a dry compile (LibreOffice cannot run Word: the runner proves only that the module compiles and that every constant in 4.6 appears once, in PriceBoardLayout.bas). Measure and report the fit cost question of 4.6 as "not measured, needs Word" for ryan's PC run.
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
- Do not tidy, shorten, re-case or re-order the name; decode entities only.
- Do not use `VBScript.RegExp`, `MSXML`, `WinHttp` or any internet call in this stage.
- Do not commit a full car page, an image, a phone number, an email or a dealer address.
- Do not edit Trimmer.bas, TrimmerSelfTest.bas, TrimmerTestData.bas or selftest.ps1.
- Do not hand-edit `PriceBoardTestData.bas`.
- Do not make the self-test compare the Word file with values worked out by the same code that made it: expected texts come from the fixtures.
- Do not save the Word file anywhere, and do not close it after the self-test passes.
- Do not start step b in step a's session, or start stage 2.

## 11. For ryan to decide afterwards
D1 to D6 if he disagrees; the fit time for 50 boards; P3 when he has the .docx; whether the board looks right when printed.

## Rules for every session in this build (about a page, standing)
Roles: ryan decides; the designer writes designs and briefs; the builder builds one step, flags flaws, does not design. One step per session: read only this file's step and the sections its "Reads" line names, then stop. Checks print a summary line plus failures; never print whole files or logs; search before reading. Never make a choice that changes what a result means: stop and ask ryan with numbered plain-words questions, last option "Something else (I'll type it)". Branch `claude/project-thread-zdpm95` (or a new `claude/` branch), open a pull request into main, do not merge without ryan's yes in words. Only read car pages ryan lists, one read each.

## Stage log
(filled in by the builder; newest first)

## Amendments
(dated notes)
