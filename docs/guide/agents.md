# Agents

An agent works in the same files as people. It has the rights of the person who gave it a key, and never more. Each change has its name on it and can be undone.

There are two doors to the same actions:

- MCP: `http://localhost:4100/mcp`
- HTTP: `http://localhost:4100/v1/<action>`, with `POST` and JSON

On your own server, use its address in place of `http://localhost:4100`.

## Get a key

Open Settings in the app. Under Agents and apps, type a name and make the key. Copy it, because it is shown once. It lasts 90 days. You can end it on the same page. A key can be for reading only.

Keep it out of code and chats. Here it is in a variable:

```
export AGENT_KEY=ok_...
```

## Connect Claude

In Claude Code:

```sh
claude mcp add --transport http office http://localhost:4100/mcp --header "Authorization: Bearer $AGENT_KEY"
```

Then ask for something, such as "Make a spreadsheet with our revenue by region, and a total".

Apps that can sign in by themselves need only the address. They open a page of the server where you say yes. The Claude apps on the web and on phones reach only servers with a public `https` address, so `localhost` does not work there. We have not tried those apps yet.

## The actions

| Action | What it does |
| --- | --- |
| `search` | Finds places in all files you may see. Without a query it lists workspaces and files |
| `fetch` | Reads a file, a part of it, its history, comments or a picture of it |
| `create` | Makes a spreadsheet, deck, document or folder |
| `edit` | Applies edits together, or none of them |
| `undo` | Takes back a change, or everything one request did |
| `download` | Gives a link to the Office file, a PDF, a picture or a CSV |
| `upload`, `open`, `restore`, `merge`, `share`, `delete` | What they say |
| `decide` | Suggests a choice in a review, or makes it if a person has handed the review over |

`GET /v1/description` describes all of them, and each edit with an example. MCP gives the same through its list of tools. `fetch` with `"what": "edits"` lists the edits of one file.

## How an edit works

1. Read what you will change. The reply has a `revision`, a `request` and a `seen`.
2. Send the edit with these three, and a new `changeId`.
3. If somebody changed what you read in the meantime, the edit is refused, and the reply says what is different. Read again and decide again.

The `changeId` begins with the generation, which is `g1-` on a new server, and has to be different each time. If you get no answer, send the same call with the same `changeId`. It is never done twice.

A refusal has a short reason that does not change, such as `not_found`, and a sentence for people. Use the reason in code.

`share`, `delete` and copies that show someone new content may answer `waiting_for_approval`, with an address. A person has to open it and say yes.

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

## Limits

One key can make 600 calls in a minute. One call can have up to 1,000 edits.
