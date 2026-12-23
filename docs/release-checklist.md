# Release checklist for the first beta

This is the list for the person who releases Sheets, Documents and Decks as a beta. It follows the [release policy](../RELEASING.md). The parts were rehearsed one by one on 23 December 2026 on a Mac with an Apple processor, without publishing anything. Other work was running on that Mac, so the times are high.

## What blocks a release today

- **The rehearsal, types and lint must pass on the final commit.** The full test run was on 0cfaf8717, where all 2,178 test files passed. After it documents, tests and the evidence check changed, and one part of the product: one repair in how a version writes down what it has announced, so that the version before can start again. The changed tests and the start, backup and contract tests ran again. The owner chose this on 23 December 2026 in place of a second full run.
- **The upload to GitHub** happens only after that. The owner approved the merge to `main` and a beta release on GitHub on the condition that everything required here passes.

The release is called `0.1.0-beta.1`, the Git tag is `v0.1.0-beta.1` and the date is 24 December 2026. The packages, archives and images say `0.1.0`: this is its first beta. That number is then used up, and the next release gets a higher one. The names and the date are written into the files already. If the date changes, the commit changes, and steps 4 and 5 count again.

## The steps

| | Command | What it proves | Time in the rehearsal |
| --- | --- | --- | --- |
| 1 | `git switch main && git status --short && git rev-parse HEAD` | The tree is clean, and you have the commit that everything below is about | at once |
| 2 | Look through every commit since the last public one for secrets, private files, names and mail addresses, also the author and committer | Nothing private becomes public. A public commit cannot be taken back | 6 min 16 s for 3,981 commits on a busy Mac, by a script outside the repository |
| 3 | `bun install --frozen-lockfile` | The libraries are the ones in the lockfile | not measured: it may need the internet |
| 4 | `bun run check` | Types, lint, formats and the main tests pass | about 34 min for 6,711 tests on an earlier commit. There are more tests now |
| 5 | `bun --no-env-file --no-install packaging/rehearse.mjs --tag 0.1.0 --from origin/main` | Everything in the next table, on one commit | about 12 to 14 min |
| 6 | `bun --no-env-file --no-install packages/checks/factory/expanded.ts` and `bun run ready beta --parts TESTS --all` | The first reports 0 errors, as on GitHub. The second says "beta: ready" only when the full run was on the last commit. For this beta it was on 0cfaf8717, so it says "beta: not ready": it counts no test for any of the 238 features, and misses SH-47-EXT, SH-60-EXT and DO-51-EXT, which need a comparison on the last commit. Any other missing line is a fault | not measured |
| 7 | Look at the results of 2 to 6. All are about the same commit, apart from the full run on 0cfaf8717, and none failed | The condition of the owner is met | |
| 8 | `git tag --annotate v0.1.0-beta.1 COMMIT --message "Agent Office SDK 0.1.0-beta.1"`, then `git show --no-patch --format=raw v0.1.0-beta.1`, and only then `git push origin main v0.1.0-beta.1` | The version has a name. The tag is not signed. The second command shows whose name and mail address become public with the tag | not rehearsed |
| 9 | Make a GitHub prerelease for the tag `v0.1.0-beta.1` with the title `Agent Office SDK 0.1.0-beta.1 (beta)`, the [notes](release-notes.md), `office-0.1.0-arm64.tar.gz`, the packages and `SHA256SUMS` | People can download it | not rehearsed |
| 10 | Download the files again, compare them with `SHA256SUMS`, and follow the guide on a clean computer | What people get is what was checked | not rehearsed |

`TESTS` in step 6 is the full path of the folder with the test reports of the full run. Each report is JUnit XML with the name `FULL_COMMIT-PART.xml`. `--run` in place of the folder runs all tests again. There is no speed run for this release: the owner decided so on 23 December 2026. The reasons for what the beta does without are in [beta-proof.json](coverage/beta-proof.json), and [v1.md](coverage/v1.md) explains them. [not-compared.json](coverage/evidence/not-compared.json) names the features that the owner releases without a comparison with Office, each with the reason and the day. The owner said yes to these eleven on 23 December 2026, and no other name may stand in it. "beta: ready" says nothing about types, lint, packaging, a fresh install, backup or restore: steps 4 and 5 prove those.

For the next release, write everything, this page included, before the full run. After it, `ready beta` accepts changes only in `docs/coverage/claims.json` and `docs/coverage/evidence/`. The proofs are renewed from the logs of the full run, and that is one more commit. `expanded.ts` stops with an error until then. So the order is: freeze, full run, the commit with the proofs, step 6, and step 5 on that last commit.

The run in one go passed for the first time on 23 December 2026, with every part good. Leave the folder alone while it runs: when a file changes, the script refuses the whole run at the end.

`packaging/rehearse.mjs` stops at the first fault. It keeps a log of each part and a summary in `packaging/dist/rehearsal/COMMIT/`. It makes its own containers and removes only those. `--offline` uses libraries that are already on the computer.

| Part | What it proves | Time when run alone | Time in one go, on a busy Mac |
| --- | --- | --- | --- |
| app | The workspace builds | 46 s | 200 s |
| packages | The twelve packages build with their types, and every library has a licence that we accept | 15 to 42 s | 97 s |
| sdk-install | A new project can install the packages and follow the guide | 19 to 33 s | 42 s |
| image | The server and the tools build, and hold no file that does not belong there | 47 s | 100 s |
| bundle | The archive that people install, 599 MB | 20 s | 83 s |
| smoke | A fresh install starts, and spreadsheets, documents and decks work over HTTP and MCP | 25 s | 33 s |
| restore | Backup and restore: on a new server, over the old one, without the record and from a damaged backup | 3 min 48 s | 3 min 36 s |
| upgrade | Data of the last version works in the new one, in the old one again, and in the new one again | 39 s | 69 s |
| checksums | `SHA256SUMS` for every file that people download | not measured | 1 s |

## What could not be rehearsed

- **Everything online:** the push, the signed tag, the GitHub release, the download and provenance. There is no script for provenance.
- **amd64:** the image for Intel and AMD processors needs a download. Leave it out of the beta or try it first.
- **The upgrade from a published version:** there is none. `--from origin/main` stands for it.

## What a person has to know

- There is no signing key, so the tag is not signed, and there is no provenance. [Beta releases](../RELEASING.md#beta-releases) says so.
- The push and the prerelease use the GitHub account of the owner.

## The release rule

The strict command `bun run ready customers --run --all` is for full releases. It stays as strict as it is, and the beta does not need it. The beta has its own command, step 6, with a list of the proofs that it does without and a reason for each.
