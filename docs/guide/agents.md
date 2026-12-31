# Agents

Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters. [What version 1 has](../release-1.md) lists the rest.

An agent works in the same files as people. It has the rights of the person who connected it, and never more. It cannot share, and it cannot delete for good. Each change has its name on it. `undo` takes back what it did to the content of files and to folders. A choice in a review can be made anew until the merge, and what is in a draft is changed in the draft.

There are two doors to the same actions:

- MCP: `http://localhost:4100/mcp`
- HTTP: `http://localhost:4100/v1/<action>`, with `POST` and JSON

On your own server, use its address in place of `http://localhost:4100`.

## Connect an agent

Settings in the app shows the address under "Agents and apps". An agent that can sign in by itself needs only that. In Claude Code:

```sh
claude mcp add --transport http office http://localhost:4100/mcp
```

The first time, a page opens where you sign in and say yes. There you also choose the organisation that the agent works in, and whether it may only read. Then ask for something, such as "Make a spreadsheet with our revenue by region, and a total".

"See and disconnect your agents" in Settings opens the page where you end a connection. The agent then loses access within about 10 seconds.

The Claude apps on the web and on phones reach only servers with a public `https` address, so `localhost` does not work there. We have not tried those apps yet.

### With a key

If only you use the server, with an owner key, Settings shows a key for agents. If Office is part of your application, your own server signs a token for each agent. [Put it in your app](put-it-in-your-app.md#let-your-agent-work-in-the-files) has the lines for it. Keep both out of code and chats. Here it is in a variable:

```
export AGENT_KEY=...
```

```sh
claude mcp add --transport http office http://localhost:4100/mcp --header "Authorization: Bearer $AGENT_KEY"
```

## In a chat app that shows files

In a chat app that supports [MCP Apps](https://github.com/modelcontextprotocol/ext-apps), `open` shows the file in the chat: the sheet, slide or page that `place` names. There the person can

- change a number, a formula or a text, and take it back with Undo,
- go to the sheet, slide or page before and after,
- ask the chat about what is chosen, open the file in the full editor, and fill the screen, as far as the chat app allows it.

It shows new changes within a few seconds and asks for them only while it can be seen. If somebody else changed the same place while the person was typing, it asks which of the two should stay. Those who may only look get nothing to change.

**Whose name a change carries.** A change made in the chat goes through the chat app with the sign-in of the person who connected it. The history shows it as "An agent for Ana Silva", also when she typed it herself, because the standard gives the server no way to tell the two apart. A change in the full editor has only her name.

A chat app without MCP Apps gets the same answer as text, with a link. One that supports a part of it loses only the rest: without `openLinks`, for example, the person gets the address to copy. We have tested this with a host of our own that uses the official library, and not yet in Claude or another chat app.

## The actions

| Action | What it does |
| --- | --- |
| `search` | Finds places in all files you may see. Without a query it lists workspaces and files |
| `fetch` | Reads a file, a part of it, its history, comments or a picture of it |
| `create` | Makes a spreadsheet, deck, document or folder |
| `edit` | Applies edits together, or none of them |
| `undo` | Takes back a change, or everything one request did |
| `download` | Gives a link to the Office file, a PDF, a picture or a CSV |
| `open` | Shows a file, or a draft of it, to the person |
| `upload`, `restore`, `merge`, `share`, `delete` | What they say |
| `decide` | Suggests a choice in a review, or makes it if a person has handed the review over |
| `session` | Lets a presenter share control of a live deck with their connected agents |

`GET /v1/description` describes all of them, and each edit with an example. The list of tools that MCP gives describes the same actions, but only the most common edits. For the others, over both doors, `fetch` with `"what": "edits"` lists the edits of one file. Name some in `place`, and you get what each takes, written like a TypeScript type, with an example. An example is one whole edit, as it stands in `edits`. Put the places and IDs of your file into it. Definitions that several edits use stand once, in `shared`.

## How an edit works

1. Read what you will change. The reply has a `revision`, a `request` and a `seen`.
2. Send the edit with these three, and a new `changeId`. Over MCP, `seen` and the revision as `baseRevision` are enough: Office reads the request from `seen`, and takes the same call with the same `seen` as the same change.
   Every place in one call means the file as you read it. If the first edit of a call inserts two rows above row 14, `A16` in the second edit is still the cell that was `A16` before the call. To reach a row that the same call inserts, name it with `as`, or send a second call.
3. If somebody else changed what you read in the meantime, the edit is refused, and the reply names every place, who changed it and how. Read again and decide again. Your own earlier edits of the same request do not count against you once you send the `seen` and the revision of their reply, or later ones. So send the latest `seen` and revision with each edit. In a deck, a document or a PDF, two edits of the same text, table or page from one reading clash: the second is refused, and you read again. Two insertions at the same place are both kept. In a spreadsheet each cell is saved on its own, so your own edits never clash there.

Prefer the slide or paragraph ID from your read. If the outline gives Costs the ID `p_257`, use `p_257/Title 1`. For a paragraph, use its returned ID directly. An insertion can turn Slide 2 into Slide 3. An edit using the revision you read can still reach the original. Its reply can report the shift. If a later number would target something else, the server refuses the whole call. Read the outline or cells again with the latest `seen`, then retry with a new `changeId`. After your own move, use the new positions in the reply.

The reply of an edit says what matters first:

| Field | What it holds |
| --- | --- |
| `changes` | First the results that you had read and that moved, then the largest moves, with `was` and `now`. Then what you wrote yourself, marked with `wrote`, in few words |
| `errors` | Calculations that fail now |
| `moved` | How many calculated results of a spreadsheet are different |
| `notes` | How many more places changed, and where |
| `alsoChanged` | Places that somebody else changed since you read them |
| `dependents` | Other files that show numbers which are different now, and the call that brings them up to date |

`undo`, `restore` and `merge` answer in the same way.

The `changeId` begins with the generation, which is `g1-` on a new server, and has to be different each time. If you get no answer, send the same call with the same `changeId`. It is never done twice. Over MCP only `create` asks for it, because a first call has no `seen` to know it by, and the same `create` twice would make two files. There it counts together with what you ask for, so the same ID for another file makes another file. For all others send the very same call again, with the same `seen`.

A refusal has a short reason that does not change, such as `not_found`, and a sentence for people. Use the reason in code.

`share`, `delete` and copies that show someone new content may answer `waiting_for_approval`, with an address. A person has to open it and say yes. Two more wait for a person, because nobody could see afterwards that a number was old:

- An edit with `"oldIsFine": true`. That is a person's word and not yours. The page lists each old number, and the person's yes makes the edit. Send the same call with the same `changeId` to see what it did, or `fetch` the address.
- A CSV in which numbers are not current. After the yes, call `download` again.

## When a linked number moves on

A number in a deck or a document that is linked to a model stays as it is until somebody updates it.

1. Change the model. `dependents` in the reply names the decks and documents that show old numbers now. It names only files that you may open, at most 20, and `more` counts the others. `fetch` the model with `what: "dependents"` to get all of them.
2. For each of them, send `edit` with `{ "edit": "updateLinks", "links": "all" }`. The reply lists each number that is different, with its old and its new value, and nothing else.

You cannot overlook an old number: the content, the outline, a picture and a download list them in `notCurrent`. A search result counts them: `notCurrent` those that are known to be old, and `notCompared` those whose source was changed and that nobody has compared yet. They may be right. `notCheckable` counts numbers from files that you may not open. We cannot say whether those are current.

Before a file goes out, ask for the numbers that nobody can check:

```sh
office fetch '{ "id": "'$ID'", "what": "trace", "only": "no_source" }' | jq -c '.sources[] | [.place, .value]'
```

Without `only`, the trace lists all numbers with a link, with a source or with neither, in the order of the file.

## What a download says about itself

| Field | What it holds |
| --- | --- |
| `notCurrent` | Numbers that are old or missing in this copy, and whether their formula was left out |
| `listUrl` | All of these as a second file, where the copy cannot say it itself: with a CSV, and with a workbook in which a cell got no note. Give both |
| `notExact` | What a PDF or a picture shows only approximately, such as a font that the server does not have |
| `notes` | That this is the file as it was uploaded, or how a copy of a draft comes back |

## Work in a draft

Send `"draft": "new"` with the first `edit`. The reply has the ID of the draft. Send it as `draft`, beside the ID of the file, with `fetch`, `edit`, `download` and `open`. A draft has no older versions to read. A downloaded draft has "(draft)" in its name, and the replies name the draft, so that nobody takes it for the file. `merge` puts it into the file.

An Office copy of a draft does not find its way back into the draft. If somebody changes it and uploads it, it becomes a new file. To go on in Office, merge first and then download the file.

To write over a linked number or one with a source, name the new source in the same call, with `citeSource` or `linkTo` behind the edit. If the link may go, say `"linksMayGo": true`.

## When a draft and the file disagree

`merge` answers `needs_review` with a `reviewUrl` if a draft and the file changed the same number. Nothing goes in until every place is decided.

1. Read the open places with `fetch`. Give it the address of the review as `id`, or the ID of the file with `"what": "draft"` and the `draft`. A place without a `choice` is open.
2. `youMay` in the reply says what your `decide` does. `suggest`: your choice is kept beside the place, and a person decides. `decide`: a person has pressed "Let the agent decide" on the page of the review, and your choice counts.
3. Send `decide` with the ID of the draft as `id`, and with `decisions`: for each place the `item`, one of its `choices` as `choice`, and `why`. One call takes up to 500 places. If one of them is refused, none of them counts, and the refusal says which one it was. If you cannot tell, send `cannot_tell` as the choice. A person then decides that place.

   ```json
   {
     "id": "d_…",
     "decisions": [
       { "item": "i_…", "choice": "draft", "why": "It matches the signed contract" },
       { "item": "i_…", "choice": "cannot_tell", "why": "Neither side names a source" }
     ],
     "changeId": "g1-decide-1"
   }
   ```

   The reply is `done` when all of them are decided. It is `suggested` when a person still has to decide at least one, and `decided` says how many are decided already.
4. Call `merge` again when nothing is open. It answers `merged`, or `closed` if every place kept what is in the file. Then the file stays as it is, and its history still shows who decided that.

The handover holds for this one merge. It ends when somebody changes the draft, takes it back, or the draft is merged or closed. If the numbers in the file change, read the places again: they have new items. Nobody but a person on our page can hand a review over, and it never covers approvals. The history shows who decided each place, the agent's reason, and who handed it over.

## Example 1: a spreadsheet over HTTP

The examples use `curl` and `jq`.

```sh
office() { curl --silent --show-error --request POST "http://localhost:4100/v1/$1" --header "Authorization: Bearer $AGENT_KEY" --header "Content-Type: application/json" --data "$2"; }

ID=$(office create '{ "type": "spreadsheet", "title": "Revenue", "changeId": "g1-'$(uuidgen)'" }' | jq -r .id)
office fetch '{ "id": "'$ID'", "what": "content" }' > seen.json

office edit '{
  "id": "'$ID'",
  "changeId": "g1-'$(uuidgen)'",
  "baseRevision": '$(jq .revision seen.json)',
  "request": "'$(jq -r .request seen.json)'",
  "seen": ["'$(jq -r .seen seen.json)'"],
  "edits": [
    { "edit": "setCells", "at": "A1", "values": [["Region", "Revenue"], ["North", 120], ["South", 80], ["Total", "=SUM(B2:B3)"]] },
    { "edit": "setStyle", "range": "A4:B4", "font": { "bold": true } }
  ]
}' | jq '{ status, revision, change }'
```

A value that begins with `=` is a formula. If the file has more than one sheet, name the sheet too, such as `Costs!A4:B4`. Both edits happen together, and one `undo` takes both back:

```sh
office fetch '{ "id": "'$ID'", "what": "content", "place": "Sheet1!A1:B4" }' | jq -c '.cells[] | map(.value)'
CHANGE=$(office fetch '{ "id": "'$ID'", "what": "history" }' | jq -r '.changes[0].id')
office undo '{ "of": ["'$CHANGE'"], "changeId": "g1-'$(uuidgen)'" }' | jq .status
```

## Example 2: a document over MCP

This is what an MCP client sends. Normally you do not write it yourself.

```sh
tool() { curl --silent --show-error "http://localhost:4100/mcp" --header "Authorization: Bearer $AGENT_KEY" --header "Content-Type: application/json" --header "Accept: application/json, text/event-stream" --data '{ "jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": { "name": "'$1'", "arguments": '"$2"' } }' | jq .result.structuredContent; }

ID=$(tool create '{ "type": "document", "title": "Report", "changeId": "g1-'$(uuidgen)'" }' | jq -r .id)
tool fetch '{ "id": "'$ID'", "what": "content" }' > seen.json

tool edit '{
  "id": "'$ID'",
  "changeId": "g1-'$(uuidgen)'",
  "baseRevision": '$(jq .revision seen.json)',
  "request": "'$(jq -r .request seen.json)'",
  "seen": ["'$(jq -r .seen seen.json)'"],
  "edits": [
    { "edit": "insertBlocks", "where": "end", "blocks": [
      { "paragraph": "Outlook", "named": "Heading 1" },
      { "paragraph": "Margins should hold next year." }
    ] }
  ]
}' | jq '{ status, revision }'

tool fetch '{ "id": "'$ID'", "what": "content" }' | jq -r '.text[].text'
curl --silent --output report.docx "$(tool download '{ "id": "'$ID'", "format": "office" }' | jq -r .url)"
```

The link from `download` works for a short time. Whoever has it can get the file.

## Preview

PDF editing is a preview. Its kind is `pdf`. Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. A PDF that you get with `download` from a spreadsheet, deck or document is not a preview.

An agent reads this in the instructions of the MCP server and in the text of `create`. In the list of common edits a preview kind is marked `(preview)`. Over HTTP, `GET /v1/description` has a field `preview` with the kinds of this server, what a preview means and the known limits of each. The field is not there if the server has no preview.

## Limits

One agent of one person can make 600 calls in a minute. One call can have up to 1,000 edits.

## Analyze a table

A workbook session accepts the same edit objects as the server. On HTTP or MCP, first fetch the edit description for `setPivot` and use the current revision and request information. A viewer cannot edit a pivot. To retry a request after losing its response, send the original request with its original change ID.

For a workbook with an empty `Sheet1`, use this batch to create a sales summary, a second count summary and a chart. The initial range excludes totals. Once bound, the chart follows the summary as members and fields change.

```ts
const result = book.edit([
  { edit: 'setCells', at: 'Sheet1!A1', values: [
    ['Region', 'Quarter', 'Sales', 'Cost'],
    ['North', 'Q1', 12, 8], ['North', 'Q2', 14, 9],
    ['South', 'Q1', 10, 7], ['South', 'Q2', 15, 10]
  ] },
  { edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:D5' },
  { edit: 'setPivot', at: 'Sheet1!F1', source: 'Deals', rows: 'Region',
    columns: 'Quarter', values: 'Sales' },
  { edit: 'setPivot', at: 'Sheet1!K1', source: 'Deals', rows: 'Region',
    columns: 'Quarter', values: 'Sales', aggregate: 'count', filtersFrom: 'Sheet1!F1' },
  { edit: 'addChart', on: 'Sheet1!F8', kind: 'column', name: 'Trend',
    data: { range: 'Sheet1!F2:H4' } },
  { edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' }
])
```

Check for a refusal before continuing. The following change shows the margin for North. Both summaries and the chart update in one change. The count summary keeps its own measure.

```ts
const changed = book.edit([{
  edit: 'setPivot', at: 'Sheet1!F1',
  filter: { field: 'Region', members: ['North'] },
  expression: { name: 'Margin', formula: '([Sales]-[Cost])/[Sales]', scope: 'group' }
}])
```

The total margin is 9/26. With `scope: 'group'` each subtotal aggregates the fields before evaluating the formula. With `scope: 'row'` it aggregates the individual row margins. Expressions accept source fields, numbers, parentheses, addition, subtraction, multiplication and division. Avoid a zero denominator.

Use `book.pivots()` to inspect the reports and `book.pivotRows('Sheet1!I4')` for contributing rows. On the server, fetch the outline and then trace the result cell. Follow the cursor for more inputs. Use the editor's **Analyze** section to set a member selection, choose a date interval, link an existing chart or calculate a measure.

After changing the underlying table, refresh with `{ edit: 'setPivot', at: 'Sheet1!F1' }`. Clear the selection with `filter: null`. Clear the calculation with `expression: null`. Detach the chart with `chart: null` before replacing its data. Detach the count summary with `filtersFrom: null` at K1 before deleting the summary at F1. If expanding a report would cover other data, the whole edit stops.

Keep an editable SDK snapshot with `book.save()`. Excel export supports a narrower set of pivots. Inspect `nativeProblem` for each report. For a static copy, `book.exportOffice('numbers')` exports the results without live pivots.

## Query a sheet and use a workbook function

In the editor, open **Names** and choose **Register function**. Enter the package `Sales`, function `Gross`, version `1`, parameters `price number, units number`, return type `Number` and expression `=ROUND(price*units,2)`. Try `=AO_Sales_Gross_v1(7.25,3)` in a cell. It should return 21.75.

To do this programmatically, send the following edit to a workbook with no previous registration. Use a new version for changes. Existing calls stay on their original version. A deleted version gives `#NAME?` until restored. Wrong input types give `#VALUE!`.

```json
{
  "edit": "setName",
  "name": "AO_Sales_Gross_v1",
  "means": "=ROUND(price*units,2)",
  "signature": {
    "package": "Sales",
    "version": 1,
    "parameters": [
      { "name": "price", "type": "number" },
      { "name": "units", "type": "number" }
    ],
    "returns": "number"
  }
}
```

Workbook functions can read only their scalar parameters. Give each parameter and the result a type of `number`, `text` or `boolean`. Use up to eight parameters and an expression of up to 512 characters and 128 tokens. You can use arithmetic, comparisons, ABS, ROUND, ROUNDUP, ROUNDDOWN, MIN, MAX, SUM, IF, AND, OR, NOT, LEN, LOWER, UPPER and TRIM. No external code runs.

Put West, East and West in A1–A3, and 2, 1 and 1 in B1–B3. In D1 enter the following formula and leave the two columns under D and E clear.

```
=QUERY(A1:B3,"select A,sum(B) group by A order by sum(B) desc")
```

The first result is West with 3. In F1 enter `=AO_Sales_Gross_v1(7.25,E1)`. Change B2 to 6 and the top result becomes East with 6. F1 changes to 43.5.

Use A or Col1 for the first column in the input range. Give a third argument of 1 to use the first row as headers. You can filter with WHERE and AND, group with GROUP BY, sort the selected columns with ORDER BY, and restrict the output with LIMIT. SUM, MIN, MAX and AVG use numeric inputs. COUNT counts nonblank values. An empty selection gives `#N/A`. QUERY is an extension. Send a numbers-only copy if the recipient needs the results in another spreadsheet application without this function.

## Present a timed deck

In the slide panel set **Advance after seconds** and choose a transition and speed. Use **Presenter view** and **Play timings**. Pause and resume retain the remaining time. Manually moving to another slide stops playback. A slide without a duration waits for you. **Loop visible slides** returns from the last visible slide to the first. The audience follows its reduced motion setting. Close and reopen the presentation after editing timings.

To set these properties through the SDK, HTTP or MCP, use a deck edit and inspect the updated outline.

```json
{"edit":"setSlide","slide":"Slide 1","advanceMs":2500,"transition":"push","transitionSpeed":"slow"}
```

Use `advanceMs: null` to return to manual advance. The timings and transitions are saved in PPTX. Loop and pause are local to the show.

### Control from another client

The presenter must allow control in the web editor. A write-enabled agent of that same person with editor access can then use `fetch` with the deck ID and `what: "presentation"`. Use the returned session and sequence for a single command. For example, replace the identifiers and sequence below with current values.

```json
{
  "id": "deck_id",
  "changeId": "unique_command_id",
  "command": {
    "action": "send",
    "session": "show_id",
    "sequence": 1,
    "control": { "action": "play" }
  }
}
```

Send that request to `session`. A waiting receipt means the command was queued. Read the presentation again for confirmation. Retry the same command with its original change ID. If the sequence has changed, inspect the current screen before choosing the next action. Other controls include pause, loop, next, previous, jump, black, show, laser, ink, erase and exit. Pointer coordinates run from zero to one within the slide. The audience receives no speaker notes. Marks disappear when you leave a slide.

The server stores the active show in one process. Route both clients to the same process. The presenter can stop agent control at any time. If the host disappears, its authorization expires after 30 seconds without a report.

## Export a slide image

Select a slide, open **Download**, then choose JPEG or PNG at 960 or 1,920 pixels wide. For other sizes use the download action. The service keeps the slide proportions. Width is in pixels from 64 to 7,680. Large pages can require a smaller width.

```json
{"id":"deck_id","format":"jpeg","place":"Slide 2","width":1920}
```

Check the response for rendering warnings before sharing the image.

## Print a deck

Open **Download** for all slides, visible slides, handouts, speaker pages or an archive of visible slide images. The full PDF includes hidden slides. Speaker pages contain private text. Editors can set headers and footers separately in the slide panel and choose handouts with two, three, four, six or nine slides on a page. Three slides stand beside lines to write on.

The same options work with the download action over HTTP and MCP. For example, print slides three and one in that order using the handout master.

```json
{"id":"DECK_ID","format":"pdf","slides":{"layout":"handouts","numbers":[3,1]}}
```

Choose `handouts2`, `handouts3`, `handouts4`, `handouts6` or `handouts9` to override the grid. Choose `notes` for speaker pages. With `slides` specified, hidden slides are skipped unless you set `includeHidden` to true. Omit `numbers` for the entire deck. Use either `slides` or `place`. An image request using `slides` returns a ZIP, limited to 32 slides and 48 MiB of encoded images.

```json
{"id":"DECK_ID","format":"png","width":1920,"slides":{"numbers":[1,2],"background":"#FFFFFF"}}
```

Editors can fetch `object` at `Notes Master` or `Handout Master`. Use an edit like this to repeat a heading. Empty text clears the field.

```json
{"edit":"setPrintMaster","kind":"handout","header":"Quarterly update","slots":4}
```

## Add a Mekko

Choose **Chart** and then **Mekko with units** or **Marimekko · percentage**. Paste cells including the headings. The first column contains category names. For units, put positive widths in the second column. The remaining columns each contain one series. Percentage mode uses the sum of each row for its width. The chart is a snapshot. You can edit the resulting PowerPoint shapes individually.

```json
{"edit":"addMekko","slide":"Slide 1","mode":"percent","position":{"x":40,"y":100,"width":880,"height":360},"series":["Base","New"],"columns":[{"label":"East","values":[30,10]},{"label":"West","values":[10,50]}]}
```

Use `order` with `width` or `total` to sort from largest to smallest. Set `otherAfter` to keep the first N categories and combine the rest. Use `horizontal` to turn the stack direction.

## Move rows or columns and format part of a cell

Use a whole-row or whole-column address and a destination on the same sheet. The destination names the position before which to insert the moved block. Moving B before E puts B between D and E. The service refuses a move that would split a protected range or a formula reference.

```json
{ "edit": "moveAxes", "range": "Sheet1!B:B", "before": "Sheet1!E:E" }
```

For a text cell containing “North region”, the following edit makes “North” bold. Offsets count UTF-16 code units from zero and exclude the end. Keep surrogate pairs intact. Read the cell's runs to inspect the result. Use a null font to clear formatting on just that span.

```json
{ "edit": "setTextStyle", "at": "Sheet1!A1", "from": 0, "to": 5, "font": { "bold": true } }
```

## Find a calculated cell

Send this body to fetch through MCP or HTTP. For the local SDK use the same find object in the options to workbook.objects.

```json
{
  "id": "a_example",
  "what": "object",
  "place": "Sheet1!A1:F5000",
  "find": { "inside": "shown", "text": "25%", "wholeCell": true },
  "limit": 50
}
```

Use value to match 0.25, shown to match 25%, or formula to match an expression. Matching ignores case unless matchCase is true. A page returns stable cell IDs, addresses and cell details. Send next as after with the same query. Restart if the service reports changed_since.

To change text, pass the eligible addresses in the in array of replaceText and use the read revision as baseRevision. Set formulas to leave to preserve the expressions. Change the inputs of calculated values and fetch again to verify the result.

## Draw on a worksheet

Upload a PNG, JPEG, GIF or BMP through the same authorized file service. Pass the returned upload ID and a description. Leave the name out for automatic numbering. A width without a height preserves the aspect ratio. The picture floats over the cell.

```json
{ "edit": "addPicture", "at": "Revenue!F2", "upload": "u_logo", "width": 80, "description": "Company logo" }
```

To replace it, pass replace with the stable picture ID instead of at. The replacement keeps its position and dimensions. Check imported crops and effects after replacement.

Create the following shapes, then use their returned IDs or qualified names to connect them.

```json
[
  { "edit": "addShape", "kind": "rect", "name": "Start", "text": "Open", "at": "Revenue!B4" },
  { "edit": "addShape", "kind": "diamond", "name": "Check", "text": "Ready?", "at": "Revenue!H9" }
]
```

```json
{ "edit": "addShape", "kind": "connector", "from": "Revenue!Start", "to": "Revenue!Check" }
```

Read the outline to confirm the labels. Use placeOnSheet to move a shape or replace its text. A straight connector follows the right edge of its first shape and the left edge of its second shape. Deleting either shape detaches that end.

### Colour criteria and checkboxes

For a range with headers, pass `by: [{column: 'Team', fill: '#ffc000'}, {column: 'Rank'}]` to sort. Matches come first unless descending is true. For setFilter use `columns: [{column: 'Item', font: '#137044'}]` to keep matching rows. Choose one saved fill or font colour per criterion. Conditional formatting can change the appearance.

For setInputRule pass `rule: {allow: 'checkbox', checked: 'Done', unchecked: 'Pending'}`. Use two distinct short text labels without commas or line breaks. Read the checkbox field on the cell, then use setCells with the chosen literal label. An empty cell starts unchecked. Other spreadsheet apps can use the validation dropdown.

### Preview a text split

On builds that advertise splitText, fetch an object with a one-column place and `split: {delimiter: ',', destination: 'Revenue!J2'}`. Each object carries the destination, the original cell and the proposed text. Check every page for collision entries. Leaving out destination starts at the original column. The first destination row must match the selection.

Send splitText with range and the same delimiter, quote and destination at the previewed revision. The default quote is a double quote. Repeat it inside a quoted field to include a literal quote. An empty quote disables quoting. Fields are text even if they begin with an equals sign. Empty fields clear their cells. Only pass overwrite when replacing all reported collisions is intended.

### Remove duplicate rows

Preview a spreadsheet with `what: 'object'`, a cell range in place and `duplicates: {keys: ['A', 'B']}`. Keys use sheet column letters. Each match has a permanent row ID, the row to delete in place and the row to keep in text. The first row is a header by default. Use headings false to include it, matchCase true for exact case or keep last to retain the last occurrence. Blank keys match blanks. Text and numeric keys are distinct.

Read every page before sending deleteRows with the same range in rows and the same duplicates options at the previewed revision. This deletes entire rows including hidden matches. Select all columns in each record. The current limits are 64 literal key columns, 10,000 rows, 100,000 key cells and four million characters of encoded keys.

### Validate a paste

Pass `validate: true` on setCells or copyCells for paste-style validation. A stop rule can refer to another value in the same proposed rectangle. If any stop rule fails, correct the listed cells and retry the batch. A selection with stop rules currently needs literal values. For an internal copy choose `what: 'values'` to paste the calculated results. Omitting validate keeps the standard write and warning behavior.

### Filter for one reader

Fetch an object with a table or rectangular place and `filterView: {name: 'East team', columns: [{column: 'Team', values: ['East']}]}`. The first row contains the headings. The reply lists matching visible row IDs and whole-row addresses. Send the view with each request. Read cell content separately for the rows you need. The query leaves shared visibility and workbook exports unchanged.

In the editor use Data → Personal filters. Apply once or save by name in this browser tab. After a reload, use Personal filters to reapply a saved view. Clear my filter returns to the shared view. Personal filters only affect display and grant no additional access.

## Inline trends and workbook protection

In a spreadsheet edit, use `{edit: 'setSparkline', target: 'Sheet1!E2:E3', source: 'Sheet1!A2:D3', kind: 'line', empty: 'gap', shared: true, axis: true}`. Each destination gets its own row of source data. Use `column` or `winLoss` for bars, and `zero` or `span` to change how blanks appear. Use a null source to remove the trends. Inspect the binding with `fetch`, `what: 'object'` and the destination as `place`. Look for `cell.sparkline`.

Use `{edit: 'protectWorkbook', on: true, allowed: ['move']}` to allow only reordering of tabs. Omit allowed to lock all tab actions. Other choices are `add`, `copy`, `delete`, `rename` and `visibility`. Editors can change these rules. Use `on: false` to unlock. The XLSX copy has one structure lock and loses the exceptions. Excel-managed locks must be changed in Excel.

Use `protectSheet` for worksheet actions and editable cells. Inspect a cell with an object fetch. Active rules appear in `cell.structure` and `cell.protection`. A locked cell in a protected sheet prevents value writes. A file role can still deny an operation on an unlocked cell. An editable range applies to all editors. Neither lock provides file encryption.

After the operations are announced, the editor offers Insert and delete → Sparklines and Data → Workbook structure. Check which edits your server advertises before using those menus.

## Moving and querying a pivot

Use a named table or a bounded range with a text heading above every column (a heading that comes twice gets a number, as in Excel). For example, send `{edit: 'setPivot', source: 'Sheet1!A1:C41', at: 'Sheet1!G2', rows: 'Region', columns: 'Quarter', values: 'Sales'}`. A second pivot on the same range can share the XLSX cache. To move it, send `{edit: 'setPivot', at: 'Sheet1!G2', moveTo: 'Summary!B4'}`. The destination must fit and all affected sheets must allow the change. Linked filters follow the pivot.

In the Tables panel choose Pivot tables, then Change fields or move. Swap rows and columns with the keyboard, choose a field from a list or drag a field to its selector. The top left cell can include a sheet name.

Use `=GETPIVOTDATA("Sales",Summary!B4,"Region","East")` for the visible East subtotal. The referenced cell must be inside the pivot. Use its new location after moving it. Refresh the report after editing source data.

Inside Analyze, select a date field and move either handle with the arrow keys. The controls snap to available days in the source. The text fields accept inclusive dates. Use `dateWindow: {field: 'Date', from: '2024-12-31', through: '2025-01-01'}` on the controlling pivot or supply null to clear both boundaries.

## Reusing a named function

Call `source.namedFunctions()` to list the visible ordinary LAMBDA definitions of an open workbook. A workbook must already be accessible to the caller. Call `destination.importFunction(source, 'PlusTax', { sheets: { Rates: 'Local rates' } })` to bind references to the corresponding cells in another workbook. A missing target sheet is refused. Choose the original local scope with `sheet` when the function is local to a tab. The destination refuses a duplicate by default. Set `onConflict: 'replace'` for an intentional replacement. Undo restores the previous definition.

For HTTP or MCP, supply a formula and `onConflict: 'refuse'` to `setName` for creation without overwriting a previous definition. The Names panel also checks for duplicates when creating names. Choose Change to edit an existing one. Keep typed, versioned registrations separate. Import does not copy other named dependencies, source cell values or external workbooks.

### Redirect a workbook source

When an imported formula points directly to another workbook, use `setOutsideLinks` with the workbook name and an accessible local spreadsheet. Omit the map to keep the original addresses. Include every referenced cell in the map if sheets or addresses changed. Each pair must have the same dimensions and the source rectangles must be disjoint.

```json
{"edit":"setOutsideLinks","workbook":"Budget.xlsx","become":{"artifact":"a_2","rangeMap":[{"from":"Plan!A1:C4","to":"Forecast!D6:F9"}]}}
```

Use `updateLinks` with the link IDs or `"links":"all"` to refresh. A failed refresh leaves the previous numbers in place. Check the refusal before relying on them.

### Check sources before trusting a result

On a local workbook session, call `sources()` to distinguish saved external references in `outside` from active local `links`. Every local link gives its saved display and revision. A lookup may return current, changed, unconfirmed, gone or not_checked_yet. Inspect the status again after a refresh. An update of all links can skip an inaccessible source. An individual link ID requests an explicit result.

### Fit a series or show error bars

Select an ordinary unstacked chart in Sheets or Decks and open Series. Linear trendline and Error bars use the selected series. Fixed amounts and percentages apply on each side. For individual amounts enter one nonnegative distance per point, including blank points, in source order.

```json
{"edit":"setSeries","chart":"Sheet1!Chart 1","series":"Sales","fit":"linear","errors":{"minus":[1,0,3],"plus":[1,2,4]}}
```

Use `{"percent":5}` for five percent or `{"fixed":2}` for two units. Set `fit` or `errors` to null to remove that setting. These edits replace value-axis error amounts. Recheck individual amounts after adding rows.

### Count a sample

In Sheets choose Insert, Chart, then Histogram or Pareto. Give one row or column with the observations. Define a bin count or enter upper bounds in increasing order. With bounds of 0 and 3, the three bins contain values up to 0, values above 0 through 3, and values above 3.

```json
{"edit":"addChart","on":"Sheet1!E2","kind":"column","snapshotBins":[0,3],"data":{"series":[{"values":"Sheet1!A1:A6"}]}}
```

Use `combo` for descending frequencies with a cumulative percentage line. Use a number in `snapshotBins` for equal-width bins. The chart is an editable snapshot. Recreate it when the sample changes. A linked external file cannot be used as a snapshot source.

The drawing SDK exposes `distributionOf(values, { bins: [0, 3], median: 'include' })`. It counts finite numbers only. The default quartile policy excludes the median of odd samples from both halves. The include policy uses it in both. Whiskers end at the most extreme observations within 1.5 interquartile ranges of the quartiles.

### Ranked categories in Decks

In a slide, choose Chart, Pareto. Paste a header row followed by one category and one nonnegative amount per row. Use distinct category names. Enter 80 for an optional 80% threshold. To create a chart with the same settings through the agent, use a fraction for the threshold.

```json
{"edit":"addChart","on":"Slide 1","name":"Issues","kind":"combo","pareto":{"threshold":0.8},"data":{"labels":["A","B","C"],"series":[{"name":"Cases","values":[2,5,3]}]}}
```

The bars show B, C and A in order. The line reaches 50%, 80% and 100%. Change the input amounts with `setChartData`. For a linked chart replace the data object with a spreadsheet reference such as `{"artifact":"a_1","range":"Sheet1!A1:B4","seriesIn":"columns"}` using the actual spreadsheet ID and permissions. Use `updateLinks` to refresh it. Apply formatting by category name so it follows the category through a change of rank. PowerPoint receives an editable combination chart. Use Agent Office to recalculate ranks after changing the inputs.

Double-click a bar, line point, dot, bubble or slice in Sheets or Decks to open its series and mark controls. The panel shows the selected value. Change the label under One mark or One slice and press Enter to save. On a chart with more than 200 categories type the mark number.

### Chart shortcuts and chat

After selecting a chart in Sheets or Decks, hold Option on Mac or Alt on other keyboards. Left and right move between plotted points. Up and down move between series, keeping the closest point number. The outline and the chart panel show the current mark.

In local Office chat try “Create an Excel workbook with a column chart of sales in Q1 and Q2, 4 and 7. Create a PowerPoint deck with a Pareto chart of late delivery, price and quality complaints, 2, 5 and 3.” The Excel chart reads its table on the first sheet. Each chart in the deck has its own slide.

To ask about a chart, select the chart in the editor, choose Read selection and send a question. To change its title choose Edit selection and ask for the new title. The selection is shared for that message. The model receives a chart description and the displayed data in the chart preview, up to 200 rows. Chat accepts a plain title. Use the chart panel for series, scale and point edits. Undo all of this reverses the request.
