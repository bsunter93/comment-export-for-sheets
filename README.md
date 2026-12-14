# Comment Export for Sheets

A Google Workspace add-on that writes every comment in a spreadsheet to a tab you can sort.

[Install it from the Google Workspace Marketplace](https://workspace.google.com/marketplace/app/comment_export_for_sheets/856300539801), or read on for how it works.

![The Comment Export tab](docs/screenshot.png)

Google Sheets keeps comments somewhere you cannot sort them, count them, or get them out.
If your review cycle happens in the comments, there is no way to answer "how many are still
open" or "which ones are on the forecast tab" without opening them one at a time.

Press one button and this adds a sheet called **Comment Export**, one row per thread:

| Sheet | Cell | Status | Author | Date | Comment | Replies | Reply thread | Last reply | Days since last activity | Thread # |
|-------|------|--------|--------|------|---------|---------|--------------|------------|--------------------------|----------|

It arrives with a filter applied and the header frozen, ordered the way the spreadsheet
reads: tab by tab, then down the rows and across the columns. After that it is ordinary
spreadsheet data, and Sheets sorts and filters it better than any sidebar would.

Each line of **Reply thread** starts with the reply's date, as in
`2026-12-01 Dana: Called back, no answer.` **Last reply** is the date and time of the newest
reply, blank when there is none. **Days since last activity** counts from the newest comment
or reply to the day you ran the export, so an open thread nobody has touched stands out. It
is a snapshot: the note on its header says which day it counts to, and rerunning the export
brings it up to date.

It also adds a sheet called **Comment Timeline**, one row per comment and per reply:

| Sheet | Cell | Thread # | Entry # | Author | Date | Text | Days since previous entry |
|-------|------|----------|---------|--------|------|------|---------------------------|

Entry 0 is the comment that opened the thread. Rows run thread by thread, oldest entry
first. Thread # is the same number as on Comment Export, so a thread's row there and its
entries here stay matched after you sort or filter either tab. The numbers are assigned on
each export, in the order Comment Export lists the threads. Days since previous entry is
the gap to the entry before it in the same thread, blank on Entry 0. It counts calendar days
in the spreadsheet's time zone, so a comment at 5pm and a reply at 9am the next morning are
1 day apart. If you track follow-ups in comments, keep each client's follow-ups as replies
in one thread: a new comment on the same cell starts a new thread and a new count.

Rerunning refreshes both tabs in place and clears anything else typed on them, so build
reports on a tab of your own. It never modifies, resolves or deletes your comments.

## Why you would want this

Sorting is the obvious use. The one I did not expect is context.

A spreadsheet's cells hold the numbers. Its comments hold the reasoning about the numbers:
why this assumption, what the pushback was, which figure is still contested and who
contested it. That commentary is usually the only written record of how the model came to
say what it says, and it lives in a sidebar that nothing else can read.

So when you hand a spreadsheet to an LLM, you hand over the what and withhold the why. It
sees 4.2% and not the three people who argued about whether 4.2% was defensible. Export the
comments to a tab and that entire discussion becomes ordinary text you can copy, paste,
attach, or pipe anywhere. The decision history stops being trapped in the file.

The same property is what makes the boring uses work. Once the threads are rows, they are
searchable, filterable, diffable, and archivable. A review cycle that happened in comments
leaves an artifact instead of evaporating when the quarter closes.

## How it works, and why it is not the obvious way

The obvious way is the Drive comments API. That turns out not to work, and the reason is
worth writing down because it is not documented anywhere I could find.

`comments.list` will tell you what a comment says, who wrote it, when, and whether it is
resolved. It will not tell you **where it is**. The anchor it returns for a Sheets comment
looks like this:

```json
{"type":"workbook-range","uid":0,"range":"761099952"}
```

That `range` is an opaque internal id. It matches no sheet id, carries no row or column,
and resolves to nothing reachable from any public API. So the single most useful field,
which cell the comment is attached to, is unrecoverable by that route.

This is why other tools do not have it. There are add-ons that export Sheets comments, and
the closest one I found reports the text or the content of the commented cell rather than
its reference. Content cannot locate anything: `4.2%` might sit in fifty places. The cell
reference is the field that makes an export usable, and it is precisely the field the
documented API will not give you.

The `.xlsx` export does carry it. `files.export` returns `xl/threadedComments/*` with the
cell reference, timestamp, author id, resolved flag and parent id all present:

```xml
<x18tc:threadedComment ref="B14" dT="2026-09-08T09:14:00.00"
    personId="{...}" id="{...}" done="0">
  <x18tc:text>Can we confirm this is net of the Q2 true-up?</x18tc:text>
</x18tc:threadedComment>
```

So the add-on asks Drive for the export, unzips it with Apps Script's built-in
`Utilities.unzip`, and reads the comment records out of the archive. No external library.

**One trap if you build something similar.** The part numbering is not the sheet numbering.
`threadedComment2.xml` was the *third* tab in testing. The only reliable mapping is:

```
workbook.xml  ->  r:id
              ->  workbook.xml.rels       ->  worksheets/sheetN.xml
              ->  that sheet's own .rels  ->  the threadedComments part
```

Index-matching the parts to the sheets will silently attribute comments to the wrong tab.

## Access model

Three scopes, all non-sensitive, which keeps this out of restricted-scope security review:

| Scope | Why |
|---|---|
| `drive.file` | Read the one file you grant, and only that file |
| `spreadsheets.currentonly` | Write the output tab |
| `script.external_request` | Call the Drive export endpoint |

Access is granted **per file**, through `requestFileScopeForActiveDocument()`. The add-on
is never given permission to your Drive. `urlFetchWhitelist` in the manifest pins the only
reachable host to the Drive files endpoint, so the claim that nothing else is contacted is
enforced rather than promised.

There is no server. Your comments go from your spreadsheet, through Google's own
infrastructure, back into your spreadsheet.

Worth knowing: Drive answers **404, not 403**, when `drive.file` has no grant on a file.
That is deliberate, so the API cannot be used to probe whether a file exists, and it means
"not found" should be handled as "ask for access again".

## Limits

- It reads **comments**. Notes are a separate Sheets feature and do not appear.
- `files.export` caps at 10MB, so a very large workbook will not run. You get a message
  rather than a silent failure.

## Install

**From the Marketplace**: [Comment Export for Sheets™](https://workspace.google.com/marketplace/app/comment_export_for_sheets/856300539801), or inside any spreadsheet go
to **Extensions → Add-ons → Get add-ons** and search for *comment export*. That is the whole
install.

**From source**, if you would rather run your own copy: three files, pasted into a
standalone Apps Script project:

- `appsscript.json`: manifest, scopes, add-on surfaces, url whitelist
- `Code.gs`: the card UI and the file-scope handshake
- `Comments.gs`: export, unzip, parse, write

Then Deploy → Test deployments → Install, and open a Sheet.

To publish it yourself you will need a standard Cloud project with the **Drive API** and the
**Google Workspace Marketplace SDK** enabled. Enabling the Drive advanced service inside
Apps Script enables it on whatever project is attached *at that moment*; switching projects
later does not carry it over, which is worth knowing before you spend an evening on it.

## License

MIT. See [LICENSE](LICENSE).

Built by [Benjamin J. Sunter](https://bensunter.com/). Write-up at
[bensunter.com/comment-export.html](https://bensunter.com/comment-export.html).
