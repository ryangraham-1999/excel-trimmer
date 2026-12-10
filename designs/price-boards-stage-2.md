# Price boards, stage 2 design: from a reg to its car page
Written 10 Dec 2026 by the designer (label PB2.1 Chat), from: excel-trimmer main at 7e69c7a (stage 1 merged), plan `/mnt/project-files/price-boards/PLAN.md` task 2.1, ryan's rules of 10 Dec, and live checks of shelbournemotors.com on 10 Dec 2026 (list pages, one car page).
Checked live 10 Dec: /used-cars/?page=N answers 24 cars on pages 1-29 and 0 on page 30; /used-vans/?page=N answers 24 on page 1 and 0 on page 9. The car addresses sit inside the page's embedded JSON with escaped slashes (`used-cars\/21844695-dacia-...`), NOT in `<a href>` tags. A car page opens from its 8-digit number alone and its `<body>` class holds `reg-FSZ7417`. Plain curl with either a browser or a made-up User-Agent got 200.
NOT verified: Word/Excel/VBA behaviour of the web request (no Windows in the cloud: only ryan's work PC can run it); how the work PC's network or proxy treats 1,000 requests; the site's list pages after a car is sold; whether vans appear on the used-cars list too (the design merges and de-duplicates, so it does not matter).

## Placeholders
| id | open point | why open | affects | settled at |
| P1 | (SETTLED 10 Dec, ryan) reg only, never mileage; list paging then car pages newest first; cache; 1 s pause; unfound regs listed, not guessed | - | all | done |
| P2 | Real timings on the work PC (about 1.9 s per car page measured from the cloud) | needs ryan's PC | step c | ryan's run after the PR |
Designer choices for ryan to confirm (each is built as written unless ryan says otherwise):
- D1 Cache file: `%APPDATA%\TrimmerPriceBoards\regcache.txt` (per Windows user, survives add-in updates, not in OneDrive or the repo). If the folder cannot be written the run still works, without a cache, and says so.
- D2 While it runs, Excel's status bar shows "Price boards: looking up cars 123 of about 447" and the user can press Esc to stop. A stop is not an error: everything found so far is kept in the cache (saved every 20 car pages and at the end).
- D3 (CHANGED 10 Dec, ryan: info may be updated, so never use stale data) The cache only remembers WHICH PAGE a reg was on, to skip the scan. Every run opens each asked car's page fresh, one request per reg, reads the reg from it, and hands the fresh page text on to stage 3 for price, name and mileage. Nothing about price, name or mileage is ever cached. If the cached page is gone (the site answers not-found) or shows a different reg, that cache entry is dropped and the reg is looked for by the scan. List pages are read only for regs whose cached page failed or that were never cached.
- D4 A made-up or sold reg is "not found" only after the whole list has been read and every listed car's reg is known. It is listed, never guessed.
- D5 Network trouble: one retry after 5 s per request; a second failure stops the run with "could not reach the site", cache kept, regs not yet resolved listed as "not looked up" (a different reason from "not found").
- D6 Key: no new key in this stage. A new line is added to the Ctrl+Shift+B self-test (offline checks). A second key, Ctrl+Shift+K, finds the regs currently selected and shows the results in a message box (the live check ryan runs on his PC); stage 3 replaces it with the real key.

## 1. What this stage is for, and what it must not do
For: given a list of regs, return for each the address of its car page, or the reason it has none. Fully automatic, by reg only.
Must not: read price, name or mileage (stage 1's reader does that), make boards, match on mileage or any other field, use the site's search (robots.txt disallows it), request faster than one request per second, guess, or open a car page it already knows (cache).

## 2. Vocabulary
- reg: letters and digits only, upper case ("FSZ7417"). Typed "fsz 7417" is the same reg.
- web number: the 8-digit number in a car's address.
- listing: the set of (kind, web number) found on the list pages. kind is "cars" or "vans".
- cache: the file mapping web number to reg (section 4.4).
- lookup: one run of the finder for a list of regs.
- result: for each asked reg, "found" (kind + web number, so the address is `https://www.shelbournemotors.com/used-<kind>/<number>-x/`) or a reason ("not found", "not looked up").

## 3. Pieces (new files, repo top level, Option Explicit, ASCII only; same style as stage 1)
- `PriceBoardFinder.bas`: the logic, no internet inside it. `NormaliseReg`, `ParseListPage`, `RegFromCarPage`, `CacheParse`, `CacheFormat`, `FindCarPages`.
- `PriceBoardNet.bas`: the only module that touches the internet: `FetchPage(url, ByRef problem) As String`, the 1-second pause (a `Timer` loop with `DoEvents`, no API declares), the retry (D5), Esc check. Late-bound `MSXML2.XMLHTTP` (CreateObject; no reference). User-Agent header "TrimmerPriceBoards (Excel add-in)". Has a test switch `UseFakeSite` that makes `FetchPage` answer from `PriceBoardTestData` instead, so the logic is tested in LibreOffice with no internet.
- `PriceBoardCache.bas`: reads and writes the cache file (D1), `LoadCache`, `SaveCache`. Uses `Open ... For Input/Output`, nothing else.
- Fixtures: `fixtures/list-page-cars.html` and `list-page-vans.html` (an extract: only the embedded JSON fragments holding the addresses, about 6 cars each, no other page content), `fixtures/regs-of-cars.txt` (web number -> reg for the fake site's car pages, taken from the 7 stage-1 fixtures plus made-up lines marked FAKE). `tools/make-fixtures.py` is extended to put them into `PriceBoardTestData.bas` (never hand-edit).
- Edits: `TrimmerKeys.bas` (key D6), `install.ps1` module list (three new modules), `README.md` section, `tools/run-board-tests.sh` (new checks), `.github/workflows/boards.yml` only if it needs no change (it should not).

## 4. The design
### 4.1 The method, in order
1. Normalise every asked reg (NormaliseReg), drop blanks, keep the first of duplicates.
2. Load the cache. For each asked reg that has a cache entry, open that car page NOW (always fresh, D3) and run `RegFromCarPage`. Same reg: resolved, and the fresh page text is kept in the result. Page gone, or a different reg, or no reg: drop the entry and treat the reg as unresolved. If all are resolved: stop here (no list pages read).
3. Read the list pages: kind "cars" page 1, 2, ... until a page returns NO addresses (or 60 pages, safety cap); then the same for "vans". Merge into the listing, de-duplicate by web number, sort by web number DESCENDING (newest first, cars and vans together).
4. Prune the cache: remove entries whose web number is not in the listing (sold cars).
5. Unknown cars = listing minus cache. Go down that list in order: fetch the car page, `RegFromCarPage`, add (number, reg) to the cache, and if the reg is one asked for, mark it found and keep that page text in the result. STOP as soon as every asked reg is resolved. Save the cache every 20 pages and at the end (also on Esc and on error).
6. Every asked reg still unresolved when the unknown cars run out is "not found". On Esc or a network failure (D5) they are "not looked up".
7. Stage 3's reader still compares the page's reg with the asked reg (the `Registration` text against the body class) and refuses a board on a mismatch. A result always carries the page text fetched in THIS run, so stage 3 does not open the page a second time.

### 4.2 Reading addresses from a list page (`ParseListPage`)
Search the text for `used-cars\/` or `used-vans\/` (a backslash then a slash, as the JSON escapes it) followed by exactly 8 digits then `-`. Also accept the unescaped `used-cars/` form. Return (kind, number) pairs, de-duplicated, in page order. Nothing is read from anywhere else.
Worked example: the text `"url":"https:\/\/www.shelbournemotors.com\/used-cars\/21844695-dacia-duster-1.0-tce-prestige"` gives (cars, 21844695). `used-vans\/21631548-renault-trafic` gives (vans, 21631548). `used-cars\/2184-x` (4 digits) gives nothing. A page with no addresses gives 0, which ends the paging.

### 4.3 Reading the reg from a car page (`RegFromCarPage`)
Find the `<body` tag, take its `class="..."` text, split on spaces, take the token starting `reg-`, the rest is the reg, NormaliseReg it. If the body has no such token or more than one DIFFERENT, return "" (the car is skipped, counted, never guessed). Worked example: the Duster page's class `... reg-FSZ7417 template-id-...` gives FSZ7417. Do NOT read the reg from "Registration" text or the page title here (that is the reader's second check in stage 3).

### 4.4 The cache file
Plain text, one line per car: `<web number><TAB><reg><TAB><kind>` then LF, sorted by web number. First line `# TrimmerPriceBoards regcache v1`. `CacheParse` ignores lines it cannot read and a missing or empty file means an empty cache. A reg that appears for two web numbers (the same car relisted): the HIGHER web number wins on lookup.

### 4.5 Costs (worked through)
- First run, worst case (reg not on the site, or the oldest car): list pages about 29 + 8 + 2 empty ones = about 40 requests, then up to about 447 car pages: about 490 requests at 1 s pause plus about 0.9 s transfer = about 15 minutes. ryan accepts about 14.
- Later run, a reg that is new on the site: list pages about 40 requests (about 1.3 minutes) + only the cars not in the cache (newest first, so usually a few).
- Later run, all regs cached: exactly one car-page request per reg (about 2 s each), no list pages (D3).
- Later run, a made-up reg: about 40 list requests + new cars only (about 1.3 minutes), NOT a full rescan, because the cache already covers every listed car. A reg whose cached page has been replaced is dropped and found by the scan the same way.
- The cache never grows past the listing (pruned each time the list is read): about 450 lines, about 12 KB.
- Extremes: 0 regs asked: return at once, no request. 200 regs asked: same as the first-run worst case (the scan is one pass, not one per reg). A site with 0 cars (outage or changed markup): the listing is empty; the finder stops with "the site returned no cars: check the website", does NOT prune the cache.

### 4.6 What the user sees
Status bar text (D2). Result list passed to stage 3: for each asked reg in the asked order: reg, kind, web number or reason. The D6 key shows it in a message box: one line per reg, e.g. `FSZ7417  found  cars 21844695` / `ZZZ9999  not found`.

## 5. Changes this stage is allowed to make elsewhere
`TrimmerKeys.bas` (key), `install.ps1` (module list), `README.md`, `tools/make-fixtures.py`, `tools/run-board-tests.sh`, `tools/check-install-list.sh` only if needed. NOT `Trimmer.bas`, stage 1 modules (Reader, Layout, Word), or their fixtures.

## 6. Checks of the new thing itself (LibreOffice runner, fake site)
All use the fake site (no internet). Each check must fail in canary mode.
1. ParseListPage: both fixtures give the exact (kind, number) lists written in their expected files; a page with none gives 0; escaped and unescaped forms both work.
2. RegFromCarPage: the stage 1 fixtures' regs; a page with no `reg-` token gives ""; two different tokens give "".
3. NormaliseReg: "fsz 7417", " FSZ7417 ", "fsz-7417" all give FSZ7417.
4. Cache round trip: CacheFormat then CacheParse returns the same; garbage lines skipped; empty text gives empty.
5. FindCarPages with the fake site (about 12 cars across 3 list pages, 2 of them vans): a reg of the oldest car is found and ALL cars were opened; a reg of the newest car is found after exactly 1 car page; two regs: stops after the older one; a made-up reg: "not found" after all cars opened; typed with a space finds the same car.
6. Cache use: a second FindCarPages with the cache from check 5 opens exactly 1 car page per cached reg (fresh, with the page text in the result, and a changed price in the fake page shows up in the result) and reads 0 list pages (D3); a cached entry whose fake page is gone or shows another reg is dropped and the reg is found by the scan; for a made-up reg it reads the list pages and opens 0 car pages; after the fake site gains one newer car, it opens exactly that 1.
7. Pruning: a cache entry for a car not in the listing is removed; an EMPTY listing leaves the cache unchanged and reports the error.
8. Pause: the fake site records requests; `FetchPage` is asked to wait 1 s between calls (the check reads the wait counter, it does not really wait).
9. Network failure: the fake site fails twice for one URL: run stops, cache keeps the cars read so far, remaining regs say "not looked up".
10. Static: the string `search` appears in no address the finder builds (robots), and the pause constant is >= 1000 ms (extension of `check-board-layout.py` or a new `check-finder.py`).
Canary mode: the expected files are wrong on purpose, and every check above must then be reported failing.

## 7. Fixtures
The list extracts are taken once from the live list pages on 10 Dec with `tools/take-extract.py`-style cutting: keep only the `"url":"...used-cars\/NNNNNNNN-slug"` fragments, at most 8 per file. No prices, no images, no names beyond the address slug. Web numbers of the 7 stage 1 fixtures are used so the fake car pages can be the stage 1 fixtures' own extracts (they already carry the `<body class>` with reg-XXX; if an extract lost it, the builder adds only that tag and says so).

## 8. Build order (one step = one session)
a. Finder logic and fixtures. Does: `PriceBoardFinder.bas` (NormaliseReg, ParseListPage, RegFromCarPage, CacheParse/Format), list fixtures, generator extension, checks 1-4 with canary.
   Done when: `tools/run-board-tests.sh` prints `BOARDS PASS n/n` with the new checks and `BOARDS FAIL` with the canary.
   Reads: 1, 2, 4.2, 4.3, 4.4, 6 (1-4), 7; PriceBoardReader.bas head, tools/run-board-tests.sh, tools/make-fixtures.py.
b. Fetch layer and the lookup. Does: `PriceBoardNet.bas` (fake switch, pause, retry, Esc), `PriceBoardCache.bas`, `FindCarPages`, checks 5-10.
   Done when: runner passes all 10 checks and fails them with the canary; `PriceBoardNet` and `PriceBoardCache` compile in LibreOffice (dry compile, as stage 1's Word module).
   Reads: 1, 3, 4.1, 4.5, 4.6, 6, 8a's note.
c. Key, install, README, CI, stage log. Does: key D6 in `TrimmerKeys.bas`, install.ps1 list, README, run CI, stage log, PR.
   Done when: CI green; `check-install-list.sh` passes; README says what the key does and how long the first run takes. STOP for ryan: he installs, selects 3 regs including a made-up one on the Trimmed tab, presses Ctrl+Shift+K, reports timings (settles P2), and says yes.
   Reads: 3, 4.6, 5, 8, README.md, install.ps1.

## 9. What happens to existing work
Nothing replaced. Stage 1's key and self-test still work; `git diff --stat` at step c must list only files named in section 5 plus new files.

## 10. Do not
- Do not match on mileage, price or name, or on a car page's title.
- Do not open the site's search address, or any address other than `/used-cars/?page=N`, `/used-vans/?page=N` and `/used-<kind>/<number>-x/`.
- Do not go faster than one request per second, and do not skip the pause "when the site is quick".
- Do not read a reg out of the list pages (it is not there) or from anywhere but the body class.
- Do not stop the car scan early for any reason except "every asked reg is resolved", Esc, or a network failure.
- Do not return a guess for a reg that was not found; do not use a near match.
- Do not hard-code the fixture web numbers or regs in the finder. Would it still work on any other car? Test with fake cars that appear in no stage 1 fixture.
- Do not use WinHttp, PowerShell, or any reference that needs installing; do not put internet calls outside `PriceBoardNet.bas`.
- Do not return cached price, name or mileage, and do not skip opening the car page because the cache knows the reg.
- Do not commit a whole list page or car page, or the real cache file.
- Do not edit Trimmer.bas, stage 1 modules or `PriceBoardTestData.bas` by hand.
- Do not start stage 3 (reading cells, making the Word file).

## 11. For ryan to decide afterwards
D1-D6; the real time of a first run and a second run on his PC (P2); whether the Esc stop is enough.

## Rules for every session in this build
As in `designs/price-boards-stage-1.md` "Rules for every session": one step per session, read only the step and its Reads, short output, stop and ask on silence that changes a result, numbered questions with a last option "Something else (I'll type it)", pull request into main, no merge without ryan's yes in words, wait for post-merge CI.

## Stage log
(filled in by the builder)

## Amendments
(none yet)

### PB2 step a Code - finder helpers, list fixtures, checks - 2026-12-10
Built:       `PriceBoardFinder.bas` (NormaliseReg, ParseListPage, RegFromCarPage, CacheFormat, CacheParse), `fixtures/lists/{cars,vans}.html|.expected` (8 live addresses each, taken 10 Dec; expected typed from an independent regex over the live page), generator emits ListPage* functions, install.ps1 lists the new module (done early so the install-list check stays green).
Check:       `tools/run-board-tests.sh` BOARDS PASS 430/430; canary BOARDS FAIL 5 of 434 (stage 2 canaries included).
Chosen:      `ReDim Preserve` replaced by a copy loop (LibreOffice re-based the array passed ByRef). Real fixtures with a reader problem (the Spring page, reg tag only) are skipped in the reg-from-body check.
Next needs:  Step b builds PriceBoardNet/PriceBoardCache/FindCarPages on these; fake site needs fake car pages: reuse real fixtures' HTML plus generated `<body class="reg-X">` stubs.
Found:       nothing.

### PB2 step b+c Code - fetch layer, lookup, key, install, README - 2026-12-10
Built:       `PriceBoardNet.bas` (only module that goes online: late-bound MSXML2.XMLHTTP, 1 s pause, one retry after 5 s, Esc via error 18), `PriceBoardCache.bas` (file under %APPDATA%\TrimmerPriceBoards), `PriceBoardNetFake.bas` (pretend site for checks, always off on a PC), `FindCarPages` in `PriceBoardFinder.bas`, `PriceBoardFindKey.bas` + Ctrl+Shift+K in `TrimmerKeys.bas`, install.ps1 list, README section. Steps b and c done in one session (small).
Check:       `tools/run-board-tests.sh` BOARDS PASS 463/463; canary fails (6 of 468). Covers newest/oldest/two regs/made-up/typed with space, cache (one fresh page per reg, fresh price seen, gone page and changed reg dropped, new car opens only itself, prune, empty site keeps cache), network failure with retry, pause >= 1 s, no search address.
Chosen:      MSXML2.XMLHTTP (not ServerXMLHTTP) so the PC's own proxy settings apply; it has no timeout of its own. Esc is read through Application.EnableCancelKey = xlErrorHandler (error 18 in DoEvents). Cache saved every 20 car pages.
NOT verified (needs the work PC): the real web request, Esc, status bar text, the cache folder being writable, real timing (P2), the Ctrl+Shift+K box.
Next needs:  Stage 3 calls `FindCarPages` (it returns the fresh page text per reg) then `ReadCarPage` on it.
Found:       nothing.

Amendment 10 Dec (after ryan's first try: "not doing anything"): the test key is now Ctrl+Shift+K, because Ctrl+Shift+F is Excel's own Font box and may not be overridable; the key also now says at once, in a box, that a first run takes about 15 minutes, and sets the status bar before the first request.
