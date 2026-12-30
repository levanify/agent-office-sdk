# Stable contracts: updates that never break an integration

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. A [throwaway test](../experiments/contracts/README.md) has checked the main ideas, and [unit 4.6](build-units.md#46-stable-contracts) builds it.

## The promise

**If your integration follows our guide, it keeps working when we update.** You never have to change your code because we changed ours.

The promise starts with the first outside customer. Until then we may still change anything, which is why the points under [room to grow](#room-to-grow-from-the-first-day) are settled now.

## What it covers

| Contract | Who relies on it |
| --- | --- |
| The 13 actions: names, inputs, replies, error codes, order of results, page sizes, and the role needed for each action, each edit and each part of a reply | Agents, through MCP, and applications, through the HTTP API and the TypeScript client |
| The 116 edits, and every kind of reply, in full | The same. Agents look edits up, so no standard tool would notice a change in them |
| The messages of the live connection | Browsers that still run yesterday's version |
| The React components: their props, theme names and states | Applications that embed our editors |
| Recorded changes and saved files | Everyone's history. These stay readable for good |
| Web addresses: the MCP server, the API, and links to files | Chat apps, bookmarks, and links inside downloaded files |

## What counts as breaking

This follows [GitHub's list](https://docs.github.com/en/rest/about-the-rest-api/api-versions), and adds what it leaves out.

| Safe | Breaking |
| --- | --- |
| A new action or edit | Removing or renaming one, or changing what it means |
| A new optional input | A new required input, or removing one |
| A new field in a reply | Removing or renaming one, or leaving it empty where it never was |
| Accepting more, such as longer titles | Accepting less. A new check counts |
| A new word in a reply, where we said that words may grow | A new word anywhere else. Renaming or dropping a word is always breaking |
| A new error code, or a clearer error text | Removing or renaming an error code |
| | Another default, order, page size, number format or date format |
| | Needing a higher role, for an action or for one edit. Turning a reading action into a writing one |
| | Leaving out what a kind of reply always had, such as the address of the approval page when the answer is "waiting" |

**Two changes need more than a check.** Giving a lower role more access needs your approval. A reworded description breaks no code, but an agent may act differently, so it needs a test with real agents.

## Room to grow, from the first day

These cost nothing now, and cannot be added later without breaking someone:

| Rule | Why |
| --- | --- |
| **Replies are open.** Each says that more fields may appear | The common MCP client saves our description and [checks every reply against it](https://github.com/modelcontextprotocol/typescript-sdk/blob/v1.x/src/client/index.ts). Written the usual way, the description forbids new fields. In our test, one added field was rejected. With an open description it was accepted |
| **Inputs are closed.** An unknown field is refused, with the closest real name | If a misspelled `reliedOn` were ignored, an edit would lose its protection, and nobody would know |
| A reply is always an object, never a bare list | Nothing can be added to a list |
| Every list comes in pages | [Adding pages later breaks clients](https://google.aip.dev/158) that expect everything |
| **Words that may grow are described as plain text,** with the known ones listed beside them | If the description held a fixed list, a client that saved it would refuse a new word. One reviewer showed that our first version did this. Now 2,121 replies of a newer server were read with the old description, and all were accepted. The other way round, 2,864 requests of old customers were read with the new description, and all were accepted too |
| Each kind of content in a reply has its own field | So a new kind is a new field, and no field changes its meaning |
| Every error has a code. The text is for people | So the text can improve |
| **What an edit takes is text for an agent to read,** in `takes` and `shared`. The exact description stands at `GET /v1/description`, and only that one is compared between releases | So the wording can get shorter and clearer without breaking anyone |
| **A field has one meaning in every kind of file, or is left out.** `moved` counts calculated results, so decks and documents do not send it | A `0` that means "nothing to count here" looks like "nothing happened" |
| What comes from a draft says so, with the ID in `draft` | So nobody takes it for the file |
| **Each kind of outcome says what its reply holds.** `done` has the ID of the change, `waiting_for_approval` the address of the page, `suggested` the address of the review, and a missing number has no `value` | A reply with a status and nothing else would fit a loose description, and the customer would be stuck. We check each of our own replies against this before it leaves. The strict form is for us alone, and the published one stays open: 6,420 random replies fit the strict form, and all of them fit the published one |
| **Every reply carries the ID of its request,** and every call can send it | [Undo and the checks on what was read](implementation-plan.md#a-request) depend on it, and adding a required field later would break everyone |
| **Every reply carries `seen`,** every call can send back the last one, and every edit has to | So an edit that arrives late is [judged by what its author knew](implementation-plan.md#the-one-conflict-rule), and not by what somebody read since |
| IDs are text with no meaning | So we can change how they are made |
| Every writing action takes a `changeId` | So a repeated call does nothing twice, [however late it comes](implementation-plan.md#database) |
| One web address for the MCP server, chosen once | ChatGPT requires [a new plugin if it changes](https://developers.openai.com/plugins/deploy/app-review) |

## When something has to change

First we look for a way to add instead. If there is none:

| Where | What happens |
| --- | --- |
| **HTTP API** | Versions are dates, such as `2027-06-01`. Each integration stays on the version it first used, until its owner moves it. A new key for the same integration changes nothing. A request can name another version in a header, so a customer can try one before moving |
| **MCP** | An action never changes its meaning. If it must, a new one appears beside it, and the old one keeps working |
| **TypeScript client** | Each release sends the version that it was built for |
| **Live connection** | Browser and server agree on a version when they connect. The server speaks every supported one |
| **React components** | The old prop keeps working, and its type marks it as outdated, so an editor shows it. Removing one needs a new major version |
| **Recorded changes** | Each old shape keeps a converter, [for good](implementation-plan.md#what-gets-recorded) |

**Inside, there is only one version.** A request in an old form is converted as it arrives, one version at a time, and the reply is converted back. [Stripe has done this since 2011](https://stripe.com/blog/api-versioning). So our own code never asks "which version is this?", and agents never find two ways to do one thing. Each converter is one file in `server/contract/`, named after its date. It never changes after release.

**How long an old version lives.** Two promises together:

- **At least 24 months** after its replacement, as GitHub does.
- **As long as a paying customer's integration uses it.** We do not remove it without that customer's agreement. So "you never have to change your code" holds for them without an end date.

For everyone else, after 24 months, replies carry the standard headers that announce the end, [`Deprecation`](https://www.rfc-editor.org/rfc/rfc9745) and [`Sunset`](https://www.rfc-editor.org/rfc/rfc8594), and we write to whoever still uses it. An old MCP action goes only when nobody has called it for 400 days as well, so that a job that runs once a year counts.

**One exception.** If an old form exposes someone's files, we close it at once, and tell the customers it affects.

**Customers who run our server themselves** update when they choose. The front-end SDK and the server each support the other's versions from the last 24 months, so they need not move on the same day. A new client first asks the server what it supports. It leaves out an input that an older server does not know, because that server would refuse it. If the input matters, such as `reliedOn`, the client says that the server must be updated.

## Chat apps keep their own copy

A change on our side does not reach every agent at the same moment:

| App | What it does |
| --- | --- |
| ChatGPT, published plugins | Scans our tools from time to time, and keeps the old description until the new one passes. [A removed tool disappears at once](https://developers.openai.com/plugins/deploy/app-review) |
| Claude's directory | New tools need no review. [The tool names on our page do](https://claude.com/docs/connectors/building/after-publishing) |
| Any agent in a running conversation | Keeps what it read when the conversation started |

So the server always accepts the previous form as well. That is the rule above, and not a special case.

**The MCP standard changes too.** The current version, [2026-07-28](https://modelcontextprotocol.io/specification/2026-07-28/changelog), removed the opening handshake and changed how a server asks a person for something. Claude's guide says to [target it and keep serving older versions](https://claude.com/docs/connectors/building/elicitation) from the same address. We use the official server library, which handles both, and test each version we serve.

## What blocks a release

| Check | Status |
| --- | --- |
| The contract is saved with every release, as plain data. A script compares the new one, and says what each difference does to customers | **Tested.** It judged 71 planned changes as expected, also one where a missing number would suddenly come with a value. Of 8,000 random changes it called 1,879 safe, and a separate library found none of them unsafe. It called 5,800 breaking, and for 5,359 of those the library found an example. It would not judge 321, and asks a person |
| The contract leaves room to grow | **Tested.** All 22 ways to break these rules were noticed |
| Recorded requests from every supported version get the same answers as before | **Tested** on a small example with three versions: 3 recorded requests, and 1,500 random ones that the old versions allowed. A converter broken on purpose was noticed |
| The last client of each supported version runs its own tests against the new server | Designed |
| Changes recorded by every past release replay to the same file. And the last release can read what the new one records, [so that going back is safe](factory.md#releases-that-take-themselves-back) | Designed |
| A report lists every public type of the React components and the client. Any difference is visible in the change | Designed, with [API Extractor](https://api-extractor.com/) |
| The server passes the [official MCP tests](https://github.com/modelcontextprotocol/conformance) for every protocol version we serve | Designed |
| If a name or description changed, agents do 20 fixed tasks with the old and the new one, and must not do worse | Designed |

The saved contracts are on [the protected list](factory.md#what-an-agent-may-do-alone). **A new edit or input is announced one release after the server can do it.** And once something has been announced, it stays: an update that goes back must not take it away again. So the list of what has been announced is kept outside the program, in the database and [beside its backups](hosting.md#stage-2-our-hosted-service). Three rules make that work:

1. The release before can already read, carry out, show and undo it. It only does not say so.
2. A server never announces less than that list, also after it went back.
3. A release that would remove something from the list is refused, like any breaking change.

How it works:

- **In the repository,** `packages/server/src/contract/announced.json` holds every name that was announced, with its day: edits, actions, what they take and answer, and addresses. It also holds what the server can do and does not mention yet. It is empty until the first version is published. `bun run contract --release 2027-01-15` writes the day of a release into it. The check of every change refuses a list that lost a name or changed a day since the last commit, and a program that lacks a name on the list.
- **Beside every server,** the same names are kept in the table `announced` and in `announced.txt` in the folder of the record. At each start the server puts the three lists together. If its own program lacks one of the names, it does not start, and says which. Otherwise it writes the whole list to both places. One day can stand in the list as `early`: its names were announced in the same release that brought them, so the version before does not know them. The server writes these down only after the next release, whose list has no `early` any more. Until then the version before still starts. The first beta did this with the names of 24 December 2026, and the second beta writes them down.
- An edit that is not announced is carried out and not listed: not among the tools, not in the description, and not in the message that names the edits there are. PDFs are the exception while they are a preview: a server that switches them on offers all their edits, and offering them promises nothing.

[Unit 4.6](build-units.md#46-stable-contracts) builds it, and 5.2 tries it: something new is announced and used, the release goes back, and the customer uses it again.

An agent may add to a contract. It cannot change what has been released, and it cannot mark its own change as safe.

**What the random test covers.** It changes names, types, limits, lists, words, nested objects and alternatives. An independent library then tries real values against both versions, 159,138 of them. Before our script compares anything, it reads the whole description and checks that it knows every word in it. If it meets something it does not understand, it says "a person must look", and never "safe". That order matters: two reviewers found changes that the earlier version had simply skipped, and called safe. Random tries cannot prove that it is always right. They can only fail to show that it is wrong.

**Known limit: new actions and new inputs are not held back.** Only a new edit stays unmentioned until it is announced. A new action, or a new input of an action or of an edit, is on the list from the first day too, but agents and apps see it in the same release that brings it. If that release has to go back, they may have used something that the older program does not know. It then refuses the call, and does nothing. In the first beta this is also so for its 43 new edits.

**What the script misses today.** Reviewers got several changes past it, such as a private field that belongs to no kind of reply. They are in [known-gaps.md](known-gaps.md), and unit 0.1 has to notice them all.

**What these checks cannot see.** A contract says what a reply looks like, not whether it is right. If a total is rounded differently, the description is the same. Only the recorded requests and the tests against Excel notice that.

### Agent Kit and Office

The Kit v1 contract adds an action version, a retry policy and the fields needed to open a reference. A link to a file contains the stable file identifier. Opening it always goes through Office with the current viewer. Links inside an Office file keep their existing meaning. When importing a Tables snapshot, include the selected source revision and the time of the copy in the file, with the user's approval. Do not copy private credentials or share a model's session evidence.

For creation, keep the same explicit changeId and identical request across a lost response. For edits, preserve the file revision and evidence from fetch. If the result is uncertain, check the latest revision and history before issuing a new edit. A conflict requires a new read and review.
