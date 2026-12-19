# Agent Office SDK

Spreadsheets, slide decks and documents that people and agents edit together, next to a chat or in an app of their own. They open and save as Excel, PowerPoint and Word files.

- Every change has a name on it, whether a person or an agent made it. A change to the content of a file can be undone.
- A number in a deck or a document can be linked to a cell in a model. When the model changes, the number is marked, and one click updates it.
- Each number can be traced back to its source.
- An agent can work in a draft. A person decides where two edits disagree, or hands that to the agent.
- Agents get 13 actions over MCP or HTTP, with the rights of the person they work for.
- Each organisation has its own users, files and history, kept apart in the database.

It runs on one computer today. Nothing is online.

## Start it

You need Node 22.23 or newer, pnpm 10 and Docker.

```bash
pnpm install
```

```bash
pnpm --filter @office/app build
```

```bash
pnpm start
```

The last command prints a link. Open it and make the first account.

## Where to go next

| You want to | Read |
| --- | --- |
| Run it yourself, also as a container | [docs/guide/run-it.md](docs/guide/run-it.md) |
| Put the workspace into your own app | [docs/guide/put-it-in-your-app.md](docs/guide/put-it-in-your-app.md) |
| Connect Claude or another agent | [docs/guide/agents.md](docs/guide/agents.md) |
| Know what works, and what does not yet | [docs/status.md](docs/status.md) |
| Understand the design | [docs/README.md](docs/README.md) |
| Change the code, as an agent or a person | [AGENTS.md](AGENTS.md) |
