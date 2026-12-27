# Release checklist for a beta

This is the list for the person who releases Sheets, Documents and Decks as a beta. It follows the [release policy](../RELEASING.md). The owner approves every publication before the tag is pushed, because the push publishes.

| | Step | What it proves |
| --- | --- | --- |
| 1 | Make a branch `release/VERSION` from `main`. Raise the number in `packaging/image-tag.mjs`, `compose.yaml`, `Dockerfile.tools`, `create-server.ts` and the guide. A number is never used twice | A file name never comes with other contents |
| 2 | `bun run contract --release DAY` | The names that customers may rely on are written down |
| 3 | Update the changelog, the [notes](release-notes.md) and [release-1.md](release-1.md). The notes have the heading `## Agent Office SDK VERSION`, and what follows it becomes the text on GitHub | People read what is in it |
| 4 | Look through every commit since the last public one for secrets, private files, names and mail addresses, also the author and committer | Nothing private becomes public. A public commit cannot be taken back |
| 5 | Open a pull request. Wait for "CI", "Every test" and "Release a beta" | Types, lint, formats, every test that GitHub can run, and the rehearsal below pass on this commit |
| 6 | Run the test files that need a Mac, one or a few at a time. `packages/checks/factory/runtime/mac-only.ts` names them | The rest of the tests pass |
| 7 | Merge with a merge commit, and wait for "CI" on `main` | `main` holds what was tested |
| 8 | `git tag --annotate TAG MERGE_COMMIT --message "Agent Office SDK VERSION"`, look at it with `git cat-file tag TAG`, then push the tag | The version has a name, and GitHub publishes it |
| 9 | Download the files again without an account, and compare them with `SHA256SUMS` | What people get is what was checked |

## What GitHub does with the tag

[release.yml](../.github/workflows/release.yml) runs `packaging/rehearse.mjs` on an arm64 machine, puts the files into a draft, downloads them again, compares them, and publishes the prerelease. It stops at the first fault, and then nothing is public. In a pull request from a branch `release/...` it does the rehearsal only.

The same script runs on a Mac with [Rust](https://rustup.rs): `bun --no-env-file --no-install packaging/rehearse.mjs --tag VERSION --from TAG_BEFORE`. It keeps a log of each part in `packaging/dist/rehearsal/COMMIT/`. Leave the folder alone while it runs: when a file changes, it refuses the whole run at the end.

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

## What a beta does without

- **amd64:** nobody has tried the image for Intel and AMD processors.
- **A signature:** there is no signing key, so the tag is not signed. [Beta releases](../RELEASING.md#beta-releases) says so.
- **The strict check:** `bun run ready customers --run --all` is for full releases and stays as strict as it is. [beta-proof.json](coverage/beta-proof.json) lists the proofs that a beta does without, and [v1.md](coverage/v1.md) explains them.
