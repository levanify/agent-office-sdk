# Release checklist

This is the list for the person who makes a release. [RELEASING.md](../RELEASING.md) has the rules. The owner approves every release before the tag is pushed, because the push publishes.

| | Step | What it proves |
| --- | --- | --- |
| 1 | Make a branch from `main`. Write the new number into `packaging/image-tag.mjs`, `packaging/container/compose.yaml`, `packaging/container/Dockerfile.tools`, `packages/server/src/deploy/create-server.ts` and the guides, also `docs/guide/use-a-deck-without-a-server.md`. Tests compare them | A file name never comes with other contents |
| 2 | `pnpm contract --release DAY` | The names that customers may rely on are written down |
| 3 | Give the changelog a part `## X.Y.Z`. It becomes the text on GitHub | People read what changed for them |
| 4 | Look through every commit since the last release for secrets, private files, names and mail addresses, also the author and committer | Nothing private becomes public. A public commit cannot be taken back |
| 5 | Open a pull request, and wait for `check`. Start "Nightly" and "Release" for the branch under Actions, and wait for both | Everything passes on this commit, also the slow tests and the rehearsal below |
| 6 | Run the test files that need a Mac, one or a few at a time. `packages/checks/factory/runtime/needs-more.ts` names them | The rest of the tests pass |
| 7 | Merge, and wait for "CI" on `main` | `main` holds what was tested |
| 8 | `git tag --annotate vX.Y.Z MERGE_COMMIT --message "Agent Office SDK X.Y.Z"`, look at it with `git cat-file tag vX.Y.Z`, then push the tag | GitHub publishes it |
| 9 | Download the files again without an account, and compare them with `SHA256SUMS` | What people get is what was checked |

## What GitHub does with the tag

[release.yml](../.github/workflows/release.yml) runs `packaging/rehearse.mjs` on an arm64 machine, puts the files into a draft, downloads them again, compares them and publishes the release. It stops at the first fault, and then nothing is public. When somebody starts it for a branch, it does the rehearsal only.

Without a terminal, publish an empty release for a new tag on the page [New release](https://github.com/levanify/agent-office-sdk/releases/new). That makes the tag. Leave the release there: the workflow puts the real one in its place.

The same script runs on a Mac with [Rust](https://rustup.rs): `node packaging/rehearse.mjs --tag VERSION --from TAG_BEFORE`. It keeps a log of each part in `packaging/dist/rehearsal/COMMIT/`. Leave the folder alone while it runs: when a file changes, it refuses the whole run at the end.

| Part | What it proves |
| --- | --- |
| app | The workspace builds |
| packages | The Rust engine and the ten packages build, with their types, and every library has a licence that we accept |
| sdk-install | A new project can install the packages and follow the guide |
| image | The server and the tools build, and hold no file that does not belong there |
| bundle | The archive that people install |
| smoke | A fresh install starts, and spreadsheets, documents and decks work over HTTP and MCP |
| engines | The Rust engine is used without a setting, gives the same numbers as the usual one, and can be turned off |
| restore | Backup and restore: on a new server, over the old one, without the record and from a damaged backup |
| upgrade | Data of the last version works in the new one, in the old one again, and in the new one again |
| checksums | `SHA256SUMS` for every file that people download |
