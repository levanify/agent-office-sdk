# Agent Office SDK

[![CI](https://github.com/levanify/agent-office-sdk/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/levanify/agent-office-sdk/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Agent Office SDK is a TypeScript toolkit for adding spreadsheets, slide decks and documents to a React app. People and AI agents can work on the same files, review changes and undo edits. Run the included app locally, embed the workspace beside a chat, or connect an agent over MCP or HTTP.

> [!IMPORTANT]
> **Beta.** Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters. See [current limitations](docs/status.md) and [release criteria](RELEASING.md).

## What is in version 1

Version 1 is **spreadsheets, documents and slide decks**. Exporting one of them to PDF is part of it and is not a preview.

**PDF editing** and the **Excel and PowerPoint add-ins** are included as previews. Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. See the [known limits of each](docs/release-1.md#preview).

Boards and tables are not part of this project any more. They are two projects of their own: [Agent Whiteboard SDK](https://github.com/levanify/agent-whiteboard-sdk) and [Agent Tables SDK](https://github.com/levanify/agent-tables-sdk).

## Run the app locally

Install Bun 1.5.0 and Docker with Compose v2. Start Docker first. The editor works without a model API key.

```sh
git clone https://github.com/levanify/agent-office-sdk.git
cd agent-office-sdk
bun install --frozen-lockfile
bun --bun run --filter @office/app build
bun run start
```

The server starts PostgreSQL 16 in Docker. Open [localhost:4100](http://localhost:4100) and **sign in with the owner key that the terminal prints**. Keep the key private. For more people, connect [Agent Access or your own application](docs/guide/run-it.md#who-your-people-are).

### Try a calculation

1. Choose **New → Spreadsheet**, enter a name and click **Create**.
2. Enter `120` in A1, `80` in A2 and `=SUM(A1:A2)` in A3. The result should be **200**.
3. Change A2 to `90`. A3 should show **210**. Use **Undo** to return to **200**.
4. Choose **Download → Excel file** to save an XLSX copy. Try **New → Upload files** to open an existing file.

Press Ctrl+C to stop the server. Run `docker compose stop` to stop PostgreSQL while keeping its data. Restart with `bun run start`. Keep the ignored `.local/` directory and Docker volume together. If port 4100 is busy, use `PORT=4200 bun run start`. The database needs port 55432 and only one local checkout can run it at a time.

## Use the SDK

| Goal | Starting point |
| --- | --- |
| Embed the workspace in React | [Build a host app with sign-in and a spreadsheet](docs/guide/put-it-in-your-app.md) |
| Edit a workbook from TypeScript | [Workbook sessions, ranges and undo](packages/sheet/README.md) |
| Connect Claude or another agent | [MCP setup and HTTP examples](docs/guide/agents.md) |
| Run a container, back up data or restore a server | [Operator guide](docs/guide/run-it.md) |

The SDK packages are built locally. After building the app, run `bun --no-env-file --no-install packaging/packages.mjs` to create twelve local package archives in `packaging/dist/archives/`. The [host app guide](docs/guide/put-it-in-your-app.md) shows how to install them together.

### Explore the API

With the server running, inspect the available actions and edit examples without a key.

```sh
curl -fsS http://localhost:4100/v1/description
```

For authenticated calls, open **Settings → Agents and apps**. It shows the MCP endpoint, `http://localhost:4100/mcp`, and how to connect an agent. HTTP clients send JSON to `POST /v1/<action>`. Both use the same permissions and history. See the [worked example](docs/guide/agents.md) to create, edit and download a file.

## Develop and contribute

The [app](app) uses the [React workspace](packages/react) and [server](packages/server). The [spreadsheet](packages/sheet), [deck](packages/deck) and [document](packages/doc) engines share [edit and undo rules](packages/core), [drawing](packages/draw) and [Office file handling](packages/ooxml).

```sh
bun run check:types
bun run check:lint
bun run check:format
bun run test packages/core
```

See [Contributing](CONTRIBUTING.md) for the full `bun run check` environment and pull request process. The [documentation index](docs/README.md) covers architecture and design decisions. Historical reports use the [original revision IDs](docs/coverage/revisions.csv).

[Get help](SUPPORT.md) · [Report a security issue privately](SECURITY.md) · [Code of conduct](CODE_OF_CONDUCT.md) · [Changelog](CHANGELOG.md)

## License

Project code is available under the [MIT License](LICENSE). Bundled [fonts](packages/draw/fonts/LICENCES.txt) and third-party libraries retain their own licenses. The packaging command generates `THIRD-PARTY-LICENCES.txt`.
