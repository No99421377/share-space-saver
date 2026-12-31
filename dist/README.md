# Share Space Saver 3.5.4

*Formerly PDF Space Saver. It now handles pictures as well as PDFs, and finds duplicate Word and Excel files.*

There are two portable exes for Windows 10/11 and Server 2016+. Nothing needs installing: copy them anywhere and run them. Both put their reports in a `reports` folder next to the exe. If that folder isn't writable, they use `Documents\Share Space Saver reports` instead.

| File | Use |
|---|---|
| `ShareSpaceSaver.exe` | The GUI: pick a job on the home page, then follow its steps |
| `ShareSpaceSaverCLI.exe` | The command line: for scheduled tasks and scripts |

> Run these from a local folder (for example `C:\Tools\ShareSpaceSaver`), not from OneDrive. Their reports, caches and state files would otherwise sync.

It works on **PDFs**, **pictures** and **Word & Excel files** (you choose which), and does two things (again, either or both):
1. **Find duplicates**, rate how sure it is about each one, and (if you choose) move the extra copies to a quarantine folder.
2. **Shrink files** without changing their content, metadata or dates. Files keep their format, name and extension.

When both are done in one run, **duplicates are handled first**, so no time is spent shrinking a file that is about to be removed.

It can also **copy a share to a new location**, slimmed down and kept in step (see *Copy to a new location*), and **check a folder for OneDrive / SharePoint**: names, file types and path lengths that will fail or cause trouble once moved (see *OneDrive / SharePoint check*).

### Which pictures
| Format | Duplicates | Shrinking |
|---|---|---|
| **JPEG** (`.jpg .jpeg .jpe .jfif`) | Yes | Yes |
| **TIFF** (`.tif .tiff`) | Yes (every page) | Yes |
| **PNG** | Yes | Yes |
| **HEIC / HEIF** (iPhone photos) | Yes | No (already very efficient) |
| **BMP, GIF, WebP** | Yes | No |
| **Camera RAW** (`.cr2 .cr3 .nef .arw .dng .orf .rw2 .raf` …) | Only byte-for-byte identical copies | No |

Files are never converted to another format, because that would change extensions and break links and shortcuts.

### Which Word and Excel files (duplicates only, never changed)
| Format | Exact copies | Same content | Same text / cells |
|---|---|---|---|
| **Word** `.docx .docm .dotx .dotm`, **Excel** `.xlsx .xlsm .xltx .xltm` | Yes | Yes | Yes |
| **CSV** | Yes | Yes (line endings, trailing spaces and encoding ignored) | Yes |
| **Word 97-2003** `.doc .dot`, **Excel 97-2003** `.xls .xlt`, **Excel binary** `.xlsb`, **RTF** | Yes | No | No |
| **Password-protected** Word/Excel files (they are encrypted) | Yes | No | No |

- **Same content** (ticked automatically, like PDFs): every part of the file is identical once the things that change on a plain open-and-save are set aside: document properties (author, last saved by, dates, total editing time), Word's editing-session ids, Excel's calculation order, the selected cell/sheet and window position, and the folder Excel last saved it in. Typical case: a copy that someone opened, clicked around in and saved somewhere else.
- **Looks the same** (with "compare … what documents say" on; *not* ticked): Word, identical text in the body, headers, footers and notes, plus identical pictures; Excel, identical sheet names, cell values and formulas, plus identical pictures. Only formatting differs (fonts, bold, colours, number formats). Documents with almost no text (under about 40 letters) aren't matched this way, so blank templates don't all pair up.
- **Possible**: same file name (ignoring "- Copy", "(2)", "v2", "final" …) with text or cells 90–99.9% the same. This is usually an **edited version**, so check which one to keep.
- Office's own lock files (`~$name.docx`, left while a file is open) are ignored.
- The preview shows the start of a Word document, or the first sheet of a workbook as a small grid.
- **Be careful with workbooks that other workbooks link to** (formulas like `=[budget.xlsx]Budget!D6`). A shortcut left in place of a removed copy doesn't keep such links working. Check those before removing.

---

## Copy to a new location (projects)
For moving a share to a new server while keeping the old one as an archive. On the home page, **Copy to a new location** sets up a *project*: a source folder, a destination folder and options. A sync then:

1. **copies every file and folder** from the source to the destination, with the dates (created, modified, accessed), attributes and, if ticked, **permissions and owner** (like `robocopy /COPYALL`),
2. **leaves out duplicates**: exact and same-content copies aren't written to the destination. The report lists each one with the copy that was kept. Look-alike copies (re-scans, resized pictures) are always copied,
3. **shrinks PDFs and pictures** in the destination copy (Lossless by default, or Automatic / Visually lossless / Off, and the optional picture size cap),
4. **never changes the source**: it is only read, so the old server keeps the original of every file, unshrunk.

**Sync again** as often as you like: only files that are new or changed since the last sync are copied (and shrunk), and files deleted from the source are removed from the destination. They are moved to a `Removed by re-sync <date>` folder, not deleted, so they can be recovered. Untick the option to keep them instead. A first copy of a big share can take days: stop it any time (or let `--max-minutes` stop it) and the next sync carries on where it left off.

How the copy is kept safe:
- **Nothing is removed if the source looks offline**: if the source can't be reached, looks empty, or a folder can't be read, nothing under it is removed from the destination. If more than 10% of the destination would be removed in one go, you're asked first (`--allow-mass-remove` on the command line).
- **A duplicate is only left out once its kept copy is safely in the destination.** If copying the kept copy fails, a duplicate is copied instead. Once a file has been copied it stays the kept copy, so a later sync never swaps a copied file for another one. If a kept copy is deleted from the source, one of its duplicates is copied in its place.
- Files are copied to a temporary `.sss-partial` name and only renamed when complete. Shrinking is then done on the destination copy with the usual safety checks.
- Folder links (junctions, symbolic links) are not followed. Paths longer than 260 characters work.
- The destination folder itself keeps the permissions it already has (an admin may have set them on purpose). Everything inside it gets the source's.

Everything the project needs lives in a hidden **`Share Space Saver project`** folder in the destination: `project.json` (the settings), `files.jsonl` (what was done to each file), the fingerprint cache, a CSV report for every sync, and the `Removed by re-sync` folders. The project can be opened and continued from any PC with **Open a project…**. Delete that folder once you've finished with the project.

Notes:
- Permissions and owner: the account running it needs to be an administrator or **Backup Operator** on both servers to copy owners (and auditing). Without that, it copies the permissions and notes "owner not copied" in the report. The account needs read access to every source file. Files it can't read are reported as errors and retried on the next sync.
- A sync looks at the source's size and Date modified to spot changes. A file changed in the destination is not noticed (the destination is meant to be read-only until you switch over).
- Run it on the **new** server if you can: the files are read across the network once and written locally.

Command line (handy for a scheduled overnight sync):
```
ShareSpaceSaverCLI project create <source> <dest> [--mode lossless|auto|visual|off] [--max-px N] [--min-mb 1]
                                  [--keep-duplicates] [--keep oldest|newest|shortest|largest] [--no-acl] [--no-mirror]
                                  [--workers N] [--min-saving 5]
ShareSpaceSaverCLI project sync   <dest> [--preview] [--max-minutes N] [--allow-mass-remove] [--workers N]
ShareSpaceSaverCLI project status <dest>
```
`sync` exits with 0 when all went well, 1 if some files had errors (they're retried next time), 4 if it was stopped early (time limit or Ctrl+C), and 5 if deleted files were held back (source offline, or more than 10% needing `--allow-mass-remove`).

## OneDrive / SharePoint check
The check itself is read only. It walks the folder (never following junctions or symbolic links, and leaving out this app's own quarantine, backup and project folders, so files you moved to a quarantine inside the folder don't show up again) and lists every file and folder that **will fail** to upload or sync, **may cause problems**, or is worth a **note**, with a suggested fix for each. The rules follow Microsoft's *Restrictions and limitations in OneDrive and SharePoint*.

Nothing is changed unless you choose fixes and apply them (see *Fixing what it finds*).

| Severity | What is checked |
|---|---|
| Will fail | Characters not allowed: `" * : < > ? / \ \|` · leading or trailing spaces · reserved names: `CON`, `PRN`, `AUX`, `NUL`, `COM0`–`COM9`, `LPT0`–`LPT9` (also with an extension, like `CON.txt`), `.lock`, `_vti_` anywhere in a name, `forms` at the top of a library, folders starting with ゛ or ဧ · characters a Mac wrote in place of `: * ?` and so on (they look normal on the share but upload wrong) · paths over **400 characters** on SharePoint · files over **250 GB** · file types your organisation blocks (you list them) |
| May cause problems | `#` or `%` in names (allowed only if your tenant has them turned on; the check can be switched off) · `;` in folder names (Office can't save into them) · names ending in a period · paths over **260 characters** once synced to a PC, or over **218** for Office files (Excel won't open them) · folder links (junctions, symbolic links) · Outlook `.pst` files · OneNote notebooks (move them with OneNote) · folders it couldn't read |
| Note | Files that don't sync and are usually safe to leave behind: `.tmp`, `desktop.ini`, `.DS_Store`, `~$` Office lock files · more than 300,000 items in total (Microsoft's sync recommendation) |

**Path lengths** are counted the way SharePoint counts them: the decoded path from `sites/…` to the end of the file name. Paste the library or folder address from the browser into *SharePoint, Teams or OneDrive folder* (any form works: the library page, a folder view, or a sharing link), and tick *The checked folder itself becomes a folder there* if the migration will create it. Left empty, `sites/SiteName/Shared Documents` is assumed. The page shows how many of the 400 characters are used before the first file. For the synced-PC check, enter the longest likely local path, such as `C:\Users\firstname.lastname\Company Name\SiteName - Documents`. When a folder is already too long, everything inside it is listed too, marked *the folder it is in is already too long*, so you know to fix the folder rather than each file.

The results table shows each item's **Name** near the start and the folder it is in at the end, so the Detail and Fix columns stay in view; scroll sideways (Shift + mouse wheel) to see long folder paths. The page has tiles for the totals, a **Show** filter (by severity or by problem), a **Path contains** filter, and *Show in folder* / *Copy path* for the selected row. Up to 20,000 rows are shown; the CSV report (saved automatically, columns `severity, problem, type, path, relative_path, detail, suggested_fix, sharepoint_path_length, size_bytes`) always has everything. A local disk is checked at roughly 10,000 items a second; a network share is slower.

### Fixing what it finds
Each row has a box at the start when there is a fix for it. Nothing is changed until you tick fixes and click **Apply ticked fixes…**. **Tick all suggested fixes** ticks every suggested fix at once. When the list is filtered (*Show* or *Path contains*), the buttons become **Tick suggested fixes in this list** and **Untick this list** and only affect the items that match, including any beyond the first 20,000 shown. For example, choose *Show: Reserved name*, tick the list, then switch to another problem. The *Show* filter also has *Has a suggested fix*. To tick a hand-picked group, select rows with Shift-click, Ctrl-click or **Ctrl+A** and press **Space**.

Select a row and **How to fix it** (under the table) shows the choices for that item. Choosing one ticks it.

| Problem | Choices |
|---|---|
| A name that isn't allowed or may cause problems (characters, spaces, reserved names, `#` `%` `;`, Mac characters, trailing period) | The suggested name · alternatives (characters replaced with `-`, removed, or a space; for reserved names `CON_.txt` or `CON file.txt`) · **your own name**, checked as you type (it says if the name still isn't allowed) · leave it |
| `.tmp`, `desktop.ini`, `.DS_Store`, `~$` lock files | Move to the quarantine folder · leave it |
| Blocked file type | Zip it: a `.zip` with the same name goes in its place, with the original's date, and the original goes to quarantine · move it to quarantine · leave it |
| Path too long (SharePoint, synced PC or Office) | **Suggested:** shorter names for the longest folders on the path, cut at a word break, just enough to fit within 400 characters on SharePoint and, when the synced-PC check is on, within 260 (218 for Office files) once synced. A folder shared by many long paths gets one rename that fixes all of them, and ticking a long path ticks every rename it needs. Or **shorten one of its folders** yourself: pick the folder and type a shorter name. It shows the new length · rename the file itself · leave it |
| Folder links, `.pst`, OneNote, folders it can't read | No automatic fix; the advice is shown |

Only one fix is kept per item: if a file is both a `~$` lock file and has a `#` in its name, moving it out wins.

**Quarantine folder**: set it in the *Fixes* card on the check page, as a full path or just a name (a name on its own goes next to the checked folder, or inside it for a drive or share root). Left empty, you're asked the first time a fix needs it. This folder, and any quarantine folder this app made, is left out of later checks, so moved files don't come back as long paths.

**Before applying**, a summary says how many files and folders will be renamed, moved or zipped, and warns that renaming changes paths: shortcuts, mapped favourites and links inside other documents (for example Excel formulas that point at another workbook) that use the old names stop working.

**When applying**, fixes are made deepest first, so renaming a folder never gets in the way of a fix inside it. If the new name is already taken, ` (2)` is added. Files keep their dates, and **folders keep their Date modified** (it is put back after each change). Every change is written straight away to a record in the reports folder (`share_space_saver_<date>_sharepoint_fixes.csv`), so it can be undone even if the run is stopped. Afterwards the folder is checked again automatically.

**Undo**: **Undo the last fixes** on the results page, or **Undo a clean-up or fix…** on the home page with any fixes record. Renamed items get their old names back, and moved or zipped files go back where they were (the zip is removed). Anything that has changed since, such as a new file with the old name, is left alone and listed.

From the command line:
```
ShareSpaceSaverCLI sharepoint <folder> [--target URL] [--include-folder-name] [--sync-root PATH] [--no-sync-check]
                              [--allow-hash-percent] [--blocked .exe,.bat] [--report file.csv] [--log file.log]
                              [--fix names|all [--quarantine DIR] [--apply]] [--exclude DIR]...
ShareSpaceSaverCLI restore    <..._fixes.csv>                                      (undo fixes)
```
- `--fix names` renames items to the suggested names. `--fix all` also moves `.tmp`, `~$` and `desktop.ini` files to `--quarantine` and zips blocked types. Long paths aren't fixed from the command line: check the suggested shorter names in the app first.
- Without `--apply` it only lists what it would do. With `--apply` it writes the record of changes next to the report (`..._fixes.csv`), then checks the folder again.
- Exit codes: `0` nothing will fail · `6` some items will fail · `1` some fixes could not be done · `2` bad arguments (for example `--fix all` without `--quarantine`) · `3` folder not found · `4` stopped.

## Duplicates

### How matches are rated
| Match | What it means | Confidence | Ticked for removal automatically? |
|---|---|---|---|
| **Exact** | Byte-for-byte identical files (SHA-256) | 100% | Yes |
| **Same content** | PDFs: same pages, text and images; only metadata or file structure differs (e.g. re-saved, or already shrunk by this tool). Pictures: identical pixels as shown (EXIF rotation applied); only metadata or file format differs (e.g. a JPEG with its photo details stripped, or the same pixels saved as PNG). Word/Excel: identical apart from document properties and saved view (see above). | 99% | Yes |
| **Looks the same** | Pages or pictures look the same at a common size: re-scans, re-exports, compressed copies, **resized copies** (e.g. a phone photo and the smaller emailed copy), photos rotated differently, and **a scan saved both as a PDF and as a picture**. PDFs are checked on sample pages with a fine-grained comparison plus the page text. | 85–98% | **No**, review it |
| **Possible** | Similar name and size, or pages/pictures that look close but with a difference somewhere (e.g. a filled-in form vs. a blank one, v2 of a report, or a burst of near-identical photos) | 60–84% | **No**, review it |

Only **Exact** and **Same content** are ever ticked for you. A look-alike can be a different version, edit or crop, so those are left for a person to check. The preview panel shows page 1 (or the picture) of both copies side by side, with the reason for the rating, such as *"The pictures look identical (4032×3024 and 1600×1200 - a resized copy)"*.

The visual comparison (on by default in the GUI) is slow the first time it sees a file. The results are remembered in `reports\fingerprints.jsonl` as they are made, so later scans of the same share only check files that are new or changed, and a scan that is cancelled, crashes or loses power carries on from where it stopped.

### Which copy is kept
In each group one copy is kept (★), and you can change it. The rules: **oldest** (default), **newest**, **shortest path**, **largest**, or **a preferred folder**. Two copies are always preferred, whatever the rule:
- A **digitally signed** PDF.
- For pictures, the **highest-resolution** copy, so a full-size photo is never removed in favour of a smaller copy. The rule then picks between copies of the same resolution.

If copies in a group have **different folder permissions**, the group is flagged ⚠, because removing a copy might cut someone off from a file they could only open in their own folder.

### What happens to removed copies
| Action | What it does |
|---|---|
| **Move to quarantine** (default) | The file is moved to `<quarantine folder>\Share Space Saver <date_time>\<original subfolders>\`. Every move is recorded in `manifest.csv` in that folder. |
| **Quarantine + shortcut** | As above, and a shortcut (`name.pdf.lnk`, `IMG_1234.jpg.lnk`) is left in the original location pointing to the copy that was kept, so people's habits and links still work. |
| **Delete permanently** | Cannot be undone. Files on network shares do **not** go to the Recycle Bin. A list of what was deleted is still written to `reports\deleted_duplicates_<date>.csv`. |

Before each file is removed it's checked again: it must still exist, with the same size and date as when scanned, and the copy being kept must still exist and be unchanged. If anything differs the file is skipped.

Pick a quarantine folder **outside** the folder you're scanning, on the same share or drive (moves are then instant). If you leave the folder empty, the app offers one when you click Run: `Share Space Saver quarantine - <folder>` next to the scanned folder, or `Share Space Saver quarantine` inside it if you scanned the root of a share. Quarantine folders, backup folders and any folder named `Share Space Saver 20…`, `Share Space Saver quarantine…` (or the old `PDF Space Saver 20…`) are always skipped by scans.

### Undoing it
GUI: **Undo a clean-up or fix…** under *Other tools* on the home page, and choose the run's `manifest.csv`, or **Undo duplicate removal** on the results page.
CLI: `ShareSpaceSaverCLI restore "<quarantine>\Share Space Saver <date_time>\manifest.csv"`.
Files go back to where they were, and any shortcuts are removed. A file is never restored over a file that now exists at the same path; that one is reported instead. Quarantine runs made by PDF Space Saver 2.0 can be undone the same way.

Once you're happy, delete old quarantine run folders yourself to free the space for good.

---

## Shrinking

### Modes
| Mode | PDFs | Pictures | Content |
|---|---|---|---|
| **Lossless** | Object streams, maximum Flate compression, unused resources removed, black-and-white images re-encoded as CCITT G4 (each one decoded again and compared pixel by pixel). | **JPEG:** the compressed data is re-packed more efficiently (optimal Huffman tables, progressive), typically 5–15% smaller with the image data untouched. **TIFF:** uncompressed, LZW or PackBits pages re-saved with Deflate (black-and-white pages with CCITT G4); uncompressed scans often shrink 90%+. **PNG:** the image data is recompressed harder. | Pixels bit-for-bit identical (checked for every file) |
| **Visually lossless** | Everything above, plus colour/grey images above 450 dpi are downsampled to 300 dpi. Flate/raw photos are re-encoded as JPEG Q85, and colour scans that are really grey are stored as grey. JPEGs are only re-encoded if they're also being downsampled. | **JPEG photos saved at a high quality** (e.g. phone photos at ~95) are re-saved at quality 85, usually 50–70% smaller. Only done when the photo was saved at least 5 points above the target quality, and refused if the result would differ visibly. Photos already at a modest quality just get the lossless re-pack. TIFF and PNG are treated losslessly. | Visually the same; pixels change slightly |
| **Auto** (CLI only) | Uses each file's suggested mode from its analysis | Same | |

### Picture size cap (optional, off by default)
Lots of photos and scans are far larger than anyone needs: a phone photo is often 6000×4000 or more. Tick **"Also scale down pictures larger than ___ pixels on the long side"** on the Scan page (or use `--max-px` on the command line) and any JPEG, TIFF or PNG bigger than that is scaled down to it, in either mode.

- **The shape stays the same.** The long side (width or height, whichever is bigger) becomes the cap and the other side is scaled by the same factor, so a 6000×4000 landscape becomes 3840×2560 and a 4000×6000 portrait becomes 2560×3840. Pictures already within the cap aren't scaled.
- **3840** (4K) is the suggested value: enough for full-screen viewing on any monitor and for prints up to about A3. Use 2560 or 1920 if the pictures are only ever viewed on screen.
- The format, name, metadata (EXIF, GPS, orientation, colour profile…) and dates are kept, exactly as for other shrinking. JPEGs are re-saved at their own quality (no higher than the Visually lossless quality in that mode); TIFF and PNG stay losslessly compressed. The stored DPI is left as it was, so the picture's *printed* size at that DPI gets smaller.
- **Black-and-white (1-bit) scans and palette PNGs are never scaled**: shrinking them would make text unreadable. Animated PNGs and TIFFs with EXIF/GPS sub-directories are left at full size too.
- The scan suggests **"Scale to 3840 px"** for oversized pictures and ticks them. This changes the pixels for good (a smaller picture can't be scaled back up), so use a **backup folder** if you might ever want the full-size originals.
- Typical savings: 6000×4000 phone photo to 3840 px, about 50%; a 5000×3500 LZW scan, about 70%.

### What it never changes
- **PDF metadata**: the Info dictionary (Author, Title, Producer, ModDate…) and XMP.
- **Picture metadata**, copied byte for byte: EXIF (date taken, camera, **GPS**, **orientation**), XMP, IPTC, colour profiles, comments, PNG text, and every TIFF tag except the ones that describe how the pixels are stored. A TIFF whose tags can't be kept exactly, or that has EXIF/GPS sub-directories, is left alone.
- **Date modified / Date accessed**: restored after writing.
- **Date created, NTFS owner, permissions (ACLs), alternate data streams**: the original file is overwritten in place rather than recreated, so all of these stay the same.
- **Digitally signed**, **encrypted** and **read-only** PDFs, and **read-only** pictures, are skipped. Animated PNGs are skipped.

### Safety checks for each file
The file is copied to local temp and optimised there, then verified. PDFs must have the same page count and page sizes and pass a full syntax check. Pictures are decoded again and compared pixel by pixel (lossless), or checked for visible differences (visually lossless), and their metadata is compared. A file is only replaced if the saving is at least the threshold you set (5% by default). If the file changed while it was being processed, it's skipped. The original is backed up first (if a backup folder is set), keeping the folder structure. If the write fails, the original is put back.

---

## GUI
The app opens on a **home page** with the three jobs side by side (stacked on a narrow window). Each card says what the job does and whether it changes anything:
- **Clean up in place**: find duplicates and shrink files where they are (the three steps below).
- **Copy to a new location**: a project that makes a slimmed-down copy and keeps it in step.
- **OneDrive / SharePoint check**: read only, until you choose fixes and apply them.

Below them, **Other tools**: *Continue the copy to …* (when a project was used before), *Undo a clean-up or fix…* (a quarantine run or SharePoint fixes), *Open the reports folder* and *Check for updates*. The **⌂ Home** button at the top left comes back to the home page from anywhere except while a job is running, and the top bar shows which job you're in.

Clean up in place has three steps, shown across the top:

1. **Scan**: choose the folder, how many files to **work on at a time**, the **file types** (*PDFs*, *Pictures*, *Word & Excel*) and what to look for (*Duplicates*, *Files that can be shrunk*). Nothing is changed. While it works, the progress line shows how many files are done and roughly how long is left.
2. **Review**: summary tiles (files found, split into PDFs and pictures), then two tabs.
   - **Duplicates**: each group with its kept copy (★) and the other copies (☑ remove / ☐ leave), with the match type, confidence, size, date and folder. Click the box to change it. Select a copy to compare it with the kept copy, and use **Keep this copy instead** to change the keeper. Right-click for Open / Show in folder. Change the keep rule for all groups at the top, or filter to one kind of match.
   - **Shrink**: each file's type, details (pages, or pixel size and JPEG quality / TIFF compression), potential (High/Medium/Low) and suggested mode. Files ticked as duplicates are greyed out, since they'll be removed first.
3. **Run**: one card for duplicates (what to do with them, the quarantine folder) and one for shrinking (mode, backup folder, and *Advanced settings* for dpi, quality and thresholds). **Preview only** is on by default: it measures everything and changes nothing. The results page then has a **Run for real now** button.

The results page shows space freed, a line for every file, and buttons to open the report or quarantine folder, or undo the duplicate removal. A CSV report is saved automatically each run. Your choices are remembered in `settings.json` next to the exe. The ◐ button switches between light and dark.

**Window size:** the window opens at a size that fits your screen and can be resized down to 900×600 (scaled for Windows display scaling). Nothing is cut off at smaller sizes:
- Toolbars and button rows wrap onto a second line.
- Descriptions re-wrap to the space available.
- The Scan and Run pages get a scrollbar when the window is short, and the two Run cards stack when it's narrow. The bottom buttons always stay visible.
- Tables get scrollbars instead of clipping columns: columns widen to fit long names and paths, and you can scroll sideways with the scrollbar or **Shift + mouse wheel**.
- The animation shrinks to fit.

While you drag a window edge, the frame follows the mouse straight away and the content re-arranges itself a moment after you pause. That keeps dragging smooth even with the full theme.

While it works, an animation plays continuously, so you can always see the app is alive: during scans a critter rummages through a filing cabinet, flinging papers; during real runs it drops an anvil on it. During a **preview** it only lowers the anvil gently on a rope, measures with a dashed outline and a clipboard, then winds it back up. Nothing gets crushed, a yellow-and-black **PREVIEW · nothing is being changed** strip runs along the floor, and a green "Preview only" line appears under the title, so you can tell at a glance that it's safe to let it finish. A real run says "Changing files" in red instead. In **dark mode** the room lights flicker out and a spotlight clunks on and follows the critter around the stage. Anything outside the beam sinks into the dark, and the critter's eyes glow when it wanders out of the light. Switching back to light mode mid-run turns the spot off and flickers the room lights back on. All the work runs in a separate background process, so the window stays responsive. If you close the window mid-run, it finishes the current file safely first, then closes.

## Command line
```
ShareSpaceSaverCLI scan    <folder> [--types pdf|pictures|office|all] [--no-recurse] [--min-mb 1] [--report file.csv]
ShareSpaceSaverCLI dupes   <folder> [--types ...] [--no-visual] [--keep oldest|newest|shortest|largest] [--exclude DIR]...
ShareSpaceSaverCLI run     <folder> [--types ...] [--mode lossless|visual|auto] [--max-px N] [--apply] [--backup DIR]
                           [--dedupe off|exact|content] [--dedupe-action quarantine|quarantine-shortcut|delete]
                           [--quarantine DIR] [--keep oldest|newest|shortest|largest] [--no-shrink] [--exclude DIR]...
                           [--files suggested|all] [--min-saving 5] [--max-minutes N] [--max-files N]
                           [--target-dpi 300] [--above-dpi 450] [--quality 85] [--no-gray] [--skip-pdfa]
                           [--state FILE | --no-state] [--workers N] [--report file.csv] [--log file.log]
ShareSpaceSaverCLI restore <manifest.csv>
```
- **`--types`** picks the files: `pdf` (the default, so existing PDF scripts behave as before), `pictures`, `office` (Word & Excel), a comma list such as `pdf,office`, or `all`. **`all` now includes Word & Excel**, so a scheduled `--types all --dedupe content` run will also quarantine Word/Excel copies that are exact or same content. Use `--types pdf,pictures` to keep the 3.0 behaviour. Pictures are often small, so with pictures consider `--min-mb 0` or a lower value than the default of 1.
- **`--max-px N`** (scan and run) also scales down JPEG, TIFF and PNG pictures whose long side is over N pixels, keeping the aspect ratio. See *Picture size cap*. Off unless given. With a state file, adding or changing the cap makes the next run look at files again that earlier runs had already done.
- **`--workers N`** (scan, dupes and run) works on N files at a time. The default is automatic: one less than the number of processors, at most 8. `--workers 1` works one file at a time, as before 3.2. Ctrl+C stops handing out new files; the ones in progress are finished or left untouched.
- **Nothing changes without `--apply`.** Without it, `run` is a dry run that reports what could be saved and which duplicates would be removed.
- **`dupes`** only reports: a CSV of every group, with keep / remove / review suggestions and the confidence. It compares how pages and pictures look unless you add `--no-visual`.
- **`run --dedupe`** removes duplicates before shrinking. Unattended runs only ever remove the sure matches: `exact` (identical files only) or `content` (identical files, plus same content / identical pixels). Look-alike and possible matches are never removed by the CLI; review those in the GUI or the `dupes` report. `--quarantine` is required unless `--dedupe-action delete`. `--no-shrink` does only the duplicate step.
- `--files suggested` (the default) only processes files rated High or Medium for shrinking. Use `all` to attempt every file; for JPEGs the lossless re-pack usually saves 5–15% even when rated Low.
- `--quality` is the JPEG quality for PDF images and for photos in visual mode.
- The **largest files are processed first**, so a run with `--max-minutes` still gets the biggest wins.
- **`--max-minutes`** stops starting new files after that many minutes, so it fits a maintenance window. The file in progress always finishes.
- **State file**: applied runs record each file they've handled (`reports\state_<id>.jsonl`). The next run skips those files unless they've changed since, so a nightly task works through a large share a bit at a time. Errors aren't recorded, so they're retried. A file that's only had a lossless pass is reprocessed by a later visual run.
- **Ctrl+C** finishes the current file safely, then stops.
- Each run writes a **CSV report** and a **log** (`.log` next to the CSV).
- **Exit codes**: `0` OK · `1` finished with some errors · `2` bad arguments · `3` folder not found · `4` stopped by Ctrl+C.
- **`sharepoint`** checks a folder for OneDrive / SharePoint and changes nothing. See *OneDrive / SharePoint check*.

Examples:
```
ShareSpaceSaverCLI dupes "\\fs01\Photos" --types pictures --min-mb 0
ShareSpaceSaverCLI dupes "\\fs01\Finance" --types office --min-mb 0
ShareSpaceSaverCLI run   "\\fs01\Scans" --types all --mode auto --dedupe content --quarantine "\\fs01\Quarantine"
ShareSpaceSaverCLI run   "\\fs01\Scans" --types all --mode lossless --apply --backup "E:\Originals" --max-minutes 360 `
                         --dedupe content --dedupe-action quarantine-shortcut --quarantine "\\fs01\Quarantine"
ShareSpaceSaverCLI restore "\\fs01\Quarantine\Share Space Saver 20261216_220000\manifest.csv"
```

## Scheduling it
Use UNC paths (`\\server\share`), not mapped drive letters; scheduled tasks don't see mapped drives. The account the task runs as needs Modify rights on the share and write access to the backup and quarantine folders. Running it **on the file server itself** with local paths is much faster, because nothing has to be copied over the network.

With a group managed service account (no password to store):
```powershell
$action    = New-ScheduledTaskAction -Execute 'C:\Tools\ShareSpaceSaver\ShareSpaceSaverCLI.exe' `
             -Argument 'run "\\fs01\Scans" --types all --mode lossless --apply --backup "E:\Originals" --max-minutes 360 --dedupe content --quarantine "\\fs01\Quarantine"' `
             -WorkingDirectory 'C:\Tools\ShareSpaceSaver'
$trigger   = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Saturday -At 10pm
$principal = New-ScheduledTaskPrincipal -UserId 'DOMAIN\gmsa-sharesaver$' -LogonType Password
$settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Hours 7) -StartWhenAvailable
Register-ScheduledTask -TaskName 'Share Space Saver' -Action $action -Trigger $trigger -Principal $principal -Settings $settings
```
With an ordinary service account, create the same task in Task Scheduler and choose **Run whether user is logged on or not**. Check the result in the task's **Last Run Result** (the exit code above) and in `reports\*.log`.

Start with a scheduled **dry run**, read the CSV, and only add `--apply` after that.

## Updates
The latest version is always at **https://github.com/No99421377/share-space-saver/releases/latest**.

- **The window** checks for a newer release a moment after it starts. It never interrupts a scan or a run, and stays quiet if there's no internet. When there is one, you choose **Update and restart** (it downloads the new exes into the same folder, checks each against GitHub's checksum, swaps them in and restarts), **Later**, or **Skip this version**. Click the **version number** at the top right to check by hand.
- **The command line** never updates itself during a run. `ShareSpaceSaverCLI update` installs a newer version; `ShareSpaceSaverCLI update --check` only reports (exit code 10 if a newer one exists), and `ShareSpaceSaverCLI --version` shows the version.
- Only the exes and this README are replaced. Your `reports` folder and `settings.json` are kept. If the folder can't be written to, you get the download page instead.

## Upgrading from PDF Space Saver 2.0
- The exes are renamed: `PDFSpaceSaver.exe` → `ShareSpaceSaver.exe` and `PDFSpaceSaverCLI.exe` → `ShareSpaceSaverCLI.exe`. **Update any scheduled task** that runs the old CLI. Without `--types` it still handles PDFs only, exactly as before.
- Old quarantine folders (`PDF Space Saver 20…`) are still skipped by scans and can still be undone.
- The duplicate cache (`reports\fingerprints.jsonl`) is rebuilt on the first scan, so that scan is slower.
- The old exes can be deleted once nothing uses them.

## Large shares and speed
- **Several files at a time.** The scan, the duplicate check and the run work on several files at once in separate worker processes (see *Work on ___ files at a time* on the Scan page, or `--workers`). In testing, 6 workers fingerprinted files about 3× faster and shrank them about 5× faster than one. Over a network share, the share or the network becomes the limit at some point: if more workers stop helping, use fewer. Workers run at below-normal priority, so the server stays responsive.
- **Folder links are never followed.** Junctions and symbolic links (copied user profiles are full of them, such as `Application Data` pointing back at its own folder) are skipped, so no folder is scanned twice and a file is never matched against itself. The Review page and the command-line log say how many were skipped.
- **Progress shows the files being worked on**, and if nothing finishes for 30 seconds the window says it is still working: the biggest files are done first and can take several minutes each.
- **Nothing is lost if a scan stops.** Fingerprints are saved as they are made, so the next scan only does the files that are left.
- **If one file crashes a worker** (a badly damaged file can do that), the other files in progress are retried one at a time, and only the file that crashes it is reported as an error.
- **Hundreds of thousands of files** work, but take time and memory: the first scan of 500,000 files can take many hours, and the scan may use a few GB of RAM. Later scans are much faster. Scanning one top-level folder at a time keeps each scan shorter, but duplicates are only found within each scan.
- Ticking, unticking or changing the kept copy redraws only that group, so the duplicate list stays quick with thousands of groups.

## Notes
- The Windows **archive bit** is set on files that change, so backups pick up the new versions. Backups and snapshots will grow at first, before space is freed.
- Optimised PDFs may show a higher PDF version number in their header (1.5+). PDF/A-1 files keep their original structure.
- Lossless JPEGs come out **progressive**: they load blurry-to-sharp in web browsers, and every normal viewer and editor opens them.
- Windows doesn't record a "Last modified by" value for PDFs or pictures. If you see one, it comes from SharePoint, a document management system or auditing, and those may log the rewrite or move.
- Moving a duplicate to quarantine keeps its dates and permissions, but if the quarantine folder is on another drive, the file takes on that folder's inherited permissions.
- While it runs, temp space on the local drive needs to be about twice the size of the largest file.
- Some antivirus products are suspicious of one-file Python exes. If yours blocks them, allow-list them.

## Source
`share_space_saver\engine.py` (PDF engine, file discovery, safe replace-in-place), `pictures.py` (picture analysis, lossless/visual shrinking and pixel fingerprints), `dupes.py` (duplicate finder, quarantine and restore), `worker.py` (background process for the GUI), `app.py` (GUI), `ui.py` (fast-drawing widgets and layouts that reflow on resize), `anim.py` (animation), `cli.py` (command line), `icon.ico` (app icon). Built with Python 3.14, pikepdf 10.18 (qpdf 12.4), Pillow 13, pypdfium2, pillow-heif 1.9 (HEIC), mozjpeg-lossless-optimization (lossless JPEG), sv-ttk and PyInstaller 6.22:
```
pyinstaller --onefile --windowed --name ShareSpaceSaver    --icon icon.ico --add-data "icon.ico;." --exclude-module numpy --collect-all pypdfium2 --collect-all pypdfium2_raw --collect-all pillow_heif --collect-all mozjpeg_lossless_optimization --collect-data sv_ttk app.py
pyinstaller --onefile --console  --name ShareSpaceSaverCLI --icon icon.ico --exclude-module numpy --exclude-module tkinter --collect-all pypdfium2 --collect-all pypdfium2_raw --collect-all pillow_heif --collect-all mozjpeg_lossless_optimization cli.py
```

**A note for anyone changing the GUI:** the Sun Valley theme draws its controls from semi-transparent images, which Windows redraws slowly, and every control that stretches or shifts during a resize gets redrawn. `ui.py` therefore replaces the stretching parts with flat equivalents in the same colours: text boxes, table borders and headers, scrollbars, card panels and buttons. Checkboxes, radio buttons, switches and dropdowns keep the theme. To keep resizing smooth:
- Use `ttk.Entry(..., style="Fast.TEntry")` for text boxes that stretch.
- Use `ui.Card` for panels, `ui.FlowFrame` for rows of controls, and `ui.WrapLabel` for text that should re-wrap.
- Don't put themed controls inside a `tk.Canvas`; they repaint very slowly there.
- Show and hide pages with `place()`/`place_forget()`, not `grid_remove()`, which sometimes left the next page undrawn.
