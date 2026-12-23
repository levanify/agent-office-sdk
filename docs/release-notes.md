# Release notes: the first beta

The full lists are in [release-1.md](release-1.md), with the facts as of 23 December 2026.

---

## Agent Office SDK 0.1.0-beta.1

24 December 2026, tag `v0.1.0-beta.1`. The files say `0.1.0`: this is its first beta.

Spreadsheets, documents and slide decks that people and agents edit together. You run the server on your own computer. It opens and saves Office files.

A beta means: use it for real trials, keep the original of every file you upload, and make backups. Interfaces can still change, and the changelog says how to move on.

### What is included

- **Sheets, Documents and Decks:** open, edit and save Excel, Word and PowerPoint files, and export them to PDF.
- **Other formats:** opens XLS, XLSB, ODS, CSV and TSV, DOC and ODT, and PPT. Saves copies as XLS, XLSB, ODS, CSV and TSV, and as DOC, ODT, RTF and HTML. A copy in another format can lose things, and the download says what.
- **New since the first public source:** a form for workbook reports, a comparison of two documents, decks saved as MP4 films, and Office files with a password. 43 more edits are announced to agents and apps.
- **Working together:** several people in one file, comments, history, undo, and drafts that are merged later.
- **Agents:** the same actions over MCP and HTTP. Sharing and deleting wait for a person.
- **Your own app:** twelve packages with React editors, and sessions that need no server.
- **Your own server:** a container with sign-in, organisations, backup and restore. It needs no internet after installation.

### Preview

Boards, Contact tables, PDF editing and the Excel and PowerPoint add-ins are previews. They can change without our compatibility promise, and important files do not belong there. The first three are off at first, and the container cannot turn them on yet.

### Security

Two faults of the source that was public before this release are repaired. Update if you run it.

**Files from the bin.** A file that came back from the bin could show people who had been given access in the meantime a value from another file that they may not open. The person who brought it back was not asked first, as they are when they share a file. This can concern everybody who runs the source that was public before this release, if several people use the same server. Nobody outside the organisation could see anything through this. The server now asks before such a file comes back, and shows nothing until the answer. The update does not look for files that came back earlier. If that matters to you, check who can open files that were in the bin and that take values from another file.

**The wrong person in your own app.** This concerns you if your page names its person with `signIn` and gives no first `token`. If somebody was also signed in to the Office server itself in the same browser, your page worked as that account and did not say so. It showed that account's files, and changes were saved in its name. Now the page works only as the person whom your app names.

### Known limits

- Office has not confirmed most results. Check important numbers and pages in Excel, Word or PowerPoint.
- Some files do not open, and some formulas give another result than Excel. [release-1.md](release-1.md#known-limits) has the counts.
- We cannot calculate formulas that come from an Excel add-in, such as one for market data. We keep the last result and mark it as out of date when one of its inputs changes, for example because the formula uses today's date. A downloaded Excel copy then shows #N/A in those cells and in the cells that depend on them, with notes that say why. It leaves out the formulas that could hide the missing number.
- Macros stay in the file and never run.
- The container is tried on arm64 only. Nobody has tried the amd64 image.
- Not tried: Windows, Safari, Firefox, touch, screen readers and real internet traffic.
- Speed was not measured on this version.
- Very large workbooks need memory and make others wait. See [Size and memory](#size-and-memory).

### Not compared with Office

These 11 features passed our own tests, but we did not compare them with Excel, Word or PowerPoint on this version. Try them with your own files before you rely on them.

- **Pivot tables:** ranks, running totals and shares of the total, slicers that several pivots share, date windows, calculated measures, and charts that follow a pivot.
- **Passwords:** a protected sheet with a password, a workbook that opens with a password, and a Word document that opens with a password. Excel and Word each opened such a file on 23 December and showed the right values. We did not repeat it on this version. The password of a protected sheet was not tried in Excel.
- **Macros and controls:** a workbook that keeps its macros, and a slide deck that keeps its macros and controls.
- **Usage rights:** a slide deck whose reading and editing rights come from a rights service.

### Size and memory

We recommend 4 GB for the server and 2 GB for each of the two processes that read and write Office files, so a computer with 10 GB or more.

- The largest workbook that can be changed has about 1.5 million numbers, or 240,000 simple formulas, or 750,000 short texts. We tried this with 4 GB. More memory does not raise it, but lets more large files be open at once.
- A larger workbook does not open in the browser. People who may edit it can download it as it was uploaded, and an agent can read it. Somebody who may only view it can read up to about 2 million cells through an agent.
- A larger workbook can be shared or moved only while it is as it was uploaded. A copy or a changed file is refused.
- Opening a very large file pauses the other people on that server for a moment. When several large files are in use, a change can take some time to be saved, 25 seconds in our trial. The page keeps what was typed and tries again.
- A program that still uses an older version of our packages can say "not saved" in that case, although the change was saved. Look before you type it again.

[Memory and large files](guide/run-it.md#memory-and-large-files) has the table.

### Install

The packages, the archives and the images say `0.1.0`, and so does the server when you ask for its version. Only the tag and the name of the release say beta. The next release gets a higher number, so a file with this name never comes with other contents.

Download `office-0.1.0-arm64.tar.gz` and `SHA256SUMS`, compare the checksum, and follow [Start it](guide/run-it.md#start-it). The packages are not on npm. [Put it in your app](guide/put-it-in-your-app.md) shows how to install the archives.

The tag is not signed, and there is no proof of where the files were built. `SHA256SUMS` shows whether a file arrived whole.

### Update and go back

Make a backup first, then follow [Update](guide/run-it.md#update). You can go back one version without a backup. A file in which somebody used something that only the new version has may not open until you update again. Nothing in it is lost.

### Report a fault

Open an issue with the version, what you did, what you expected and what happened. Use a small file that you made up, never a customer's file, a password or a whole log. Report a security problem [privately](../SECURITY.md).
