# Release checklist for the first beta

This is the list for the person who releases Sheets, Documents and Decks as a beta. It follows the [release policy](../RELEASING.md). The parts were rehearsed one by one on 23 December 2026 on a Mac with an Apple processor, without publishing anything. Other work was running on that Mac, so the times are high.

## What blocks a release today

- **The full check and the rehearsal must pass on the final commit.** Results of an earlier commit do not count.
- **The ready command refuses a beta**, because its rule was made for the whole product. [The release rule](#the-release-rule) has a proposal. A person has to agree to it.
- **The version and the date** are not written into the changelog, the policy and the notes yet.
- **Nobody has decided to publish yet.** That decision, the signing key and the GitHub account belong to a person.

## The steps

| | Command | What it proves | Time in the rehearsal |
| --- | --- | --- | --- |
| 1 | `git switch main && git status --short && git rev-parse HEAD` | The tree is clean, and you have the commit that everything below is about | at once |
| 2 | Look through every commit since the last public one for secrets, private files and names | Nothing private becomes public. A public commit cannot be taken back | 2 min 14 s for 2,979 commits, by a script outside the repository |
| 3 | `bun install --frozen-lockfile` | The libraries are the ones in the lockfile | not measured: it may need the internet |
| 4 | `bun run check` | Types, lint, formats and the main tests pass | about 34 min for 6,711 tests on an earlier commit. There are more tests now |
| 5 | `bun --no-env-file --no-install packaging/rehearse.mjs --tag VERSION --from LAST_VERSION` | Everything in the next table, on one commit | see below |
| 6 | Write the version and the date into `CHANGELOG.md`, `RELEASING.md`, `SECURITY.md` and the notes. Commit, and do 4 and 5 again | The checked commit is the one that people get | |
| 7 | **A person decides to publish** | | |
| 8 | `git tag --sign vVERSION COMMIT && git push origin main vVERSION` | The version has a signed name | not rehearsed |
| 9 | Make a GitHub prerelease with the [notes](release-notes.md), the archive, the packages and `SHA256SUMS` | People can download it | not rehearsed |
| 10 | Download the files again, compare them with `SHA256SUMS`, and follow the guide on a clean computer | What people get is what was checked | not rehearsed |

The run in one go took a little over 12 minutes. All its parts were good, but it does not count as a pass: files were changed during it, and the script refused it at the end for that reason. Leave the folder alone while it runs.

`packaging/rehearse.mjs` stops at the first fault. It keeps a log of each part and a summary in `packaging/dist/rehearsal/COMMIT/`. It makes its own containers and removes only those. `--offline` uses libraries that are already on the computer.

| Part | What it proves | Time when run alone | Time in one go, on a busy Mac |
| --- | --- | --- | --- |
| app | The workspace builds | 46 s | 135 s |
| packages | The twelve packages build with their types, and every library has a licence that we accept | 15 to 42 s | 54 s |
| sdk-install | A new project can install the packages and follow the guide | 19 to 33 s | 31 s |
| image | The server and the tools build, and hold no file that does not belong there | 47 s | 73 s |
| bundle | The archive that people install, 599 MB | 20 s | 58 s |
| smoke | A fresh install starts, and spreadsheets, documents and decks work over HTTP and MCP | 25 s | 32 s |
| restore | Backup and restore: on a new server, over the old one, without the record and from a damaged backup | 3 min 48 s | 4 min 11 s |
| upgrade | Data of the last version works in the new one, in the old one again, and in the new one again | 39 s | 103 s |
| checksums | `SHA256SUMS` for every file that people download | not measured | 1 s |

## What could not be rehearsed

- **Everything online:** the push, the signed tag, the GitHub release, the download and provenance. There is no script for provenance.
- **amd64:** the image for Intel and AMD processors needs a download. Leave it out of the beta or try it first.
- **The upgrade from a published version:** there is none. `--from origin/main` stands for it.

## What needs a person

- The decision to publish, the signing key and the GitHub account.
- The decision on the release rule below.

## The release rule

`bun run ready customers --run --all` was made for all 241 original lines and 406 roadmap entries, including Boards, Contact tables and PDF. For a beta of three products it still refuses, because:

- 71 lines wait for a comparison with real Office (`officeSaid` in `packages/checks/factory/release/judged.data.ts` is empty);
- the lines of the units 1.6 to 1.10, 1.12 to 1.15, 2.3 to 2.5, 3.3, 4.1, 4.4, 5.2, 5.3, 5.5 and 5.6 wait for the owner's look (`ownerSaid` is empty);
- it wants a full speed run on the same commit;
- `v1At` in `packages/checks/factory/expanded/v1.ts` makes all 406 entries active, also those of the previews.

This is a proposal for a rule that fits the beta. Nothing of it is changed here:

1. Add a release `beta` beside `app`, `chat` and `customers` in `releases.data.ts`, and leave `customers` as strict as it is.
2. Give each line and entry its product. The beta counts Sheets, Documents, Decks and what they share. For Boards, Contact tables and PDF editing it uses the `deferred` list that `v1Report` has already, with the reason "preview".
3. Let the beta accept a missing Office or speed proof only from a list with the feature, the proof that is missing and a short reason. The answer prints that list and never calls such a line proven.
4. Keep refusing for a failed or skipped test, an unclean commit, a missing run and a missing rehearsal summary of the same commit.
