# T10 embedding guide installation

T10 and WORK-H4 require a fresh customer folder to install both public entry points and every transitively required Office package from the supplied archives. The guide names the React and server tarballs directly and resolves internal workspace dependencies through local file overrides. Follow the actual package manifests. Include Board and the Table provider introduced by RT-01. Do not infer coverage from a fixed list of older package names or from the compiler harness, which links dependencies from the checkout.

Run the installation part of the guide on its own, without starting an identity provider, database, Office service or browser. Use a private temporary project, prebuilt SDK archives, Bun 1.5.0 and cached third-party libraries. Validate the types in the extracted guide files. Fail on an incomplete package graph and remove the temporary project on success and failure. The full guide must still set up a fresh organisation, use an independent host sign-in and demonstrate a saved edit and calculated total on the spreadsheet.

Test the documented dependency graph from an empty customer directory. Protect the original guide, bundled dependencies and independent sign-in instructions from accidental omissions. Record separate evidence for the actual archived packages, the live local identity and editor workflow, a guide-only agent and the owner review of unit 5.6. Installation success alone cannot close T10.

## Installation evidence

Revision `6be6f9ba` recorded the [failed comparison](evidence/work-h4-6be6f9ba-guide-archives-red.json). The guide omitted Board and Table. A separate installation of the SDK archives from `b0078251` failed to resolve Board from both public packages. Those archives predate the server’s Table dependency.

Revision `8ff37f10` passed the [isolated dependency test](../../packages/checks/src/server/guide-archives.test.ts) with ten Office packages. The test builds local manifest archives, follows the workspace graph and includes the incoming Table dependency. It uses an empty cache. The real archive trial used copies of the twelve SDK archives from `b0078251` and cached third-party packages, with network access denied. The [guide](../guide/put-it-in-your-app.md) installed and compiled in a new folder. Removing either guide boundary, omitting Board, skipping the compiler step or inserting an invalid type each failed independently. All six runs left no customer project behind.

With freshly built archives under `packaging/dist/archives`, repeat the installation check from the repository root.

```sh
bun --no-env-file --no-install packaging/follow-guide.mjs --install-only
```

## Remaining T10 checks

Repeat the archive check on the integrated revision with the actual Table provider. For the live example, reserve ports 4200, 4310, 4311 and 55433, Docker with Postgres 16, an unused `customer-database` container and volume name, and Chrome. Use a disposable host identity. The default guide runner checks the local app, calculated total, saved edit and selection callback. It stops before the agent section.

[Unit 5.6](../build-units.md#56-plugin-skill-developer-guide-your-review) also requires a fresh agent with access only to the guide and distribution to show a working spreadsheet in its own app with independent sign-in. Record that trial and the owner review separately. T10 and WORK-H4 remain open.

## Independent trial and repeatable check

T10, WORK-H4 and WORK-G1 require the guide to work without access to the checkout. On 22 December 2026 a fresh agent received only the guide and the twelve archives built at `0abfedf5648ca9114e1168ca84146593b26a7472`. In an empty project with Bun 1.5.0, Postgres 16 and a local cache it installed 144 packages, checked 740 files and built the example. The agent set up a disposable organisation, generated its own host sign-in and opened Budget beside the chat in Chrome. B2 and B3 showed 120 and 80. B4 showed 200. Editing B2 to 145 changed B4 to 225. A new browser context showed revision 2 with the edit and SUM formula intact. The services, database, temporary credentials and trial storage were removed. This exercised the local development server. The owner review of unit 5.6 remains outstanding.

The delivered SHA-256 values identify this trial only. Repeat it on the release candidate. Whenever the guide changes, require fresh independent evidence before updating the guide fingerprint in the regression case.

```text
9eaa1f3673c429ab41b74983d6ba1263095d22143a7620e58c965f783df8b1bf  put-it-in-your-app.md
7a2f859bf7f5aebe930f42088b78440a5bf9be791aac6946236d8ae57a3020d5  office-board-0.1.0.tgz
13949cf5ee751dad4f91973926497ea0567559f8f2d9140d7a1c119cbc04cfd5  office-core-0.1.0.tgz
40c704db4fac28b905e2a380ba322105192384caf5f9ddd4fb97d8f78f7d8bf2  office-deck-0.1.0.tgz
35df5de3548d1cd6ef01119e085841d612ab390df86bda53a71f6d505334d626  office-doc-0.1.0.tgz
30e0967fe833a24a271c6ab08bbbf9fd890e8b017d46bc2a2f8ab3496d878175  office-draw-0.1.0.tgz
74e8c0f23bbfa9083d0079a6df892c5ab5adee57e120c7be34712ddf8c25661b  office-office-addins-0.1.0.tgz
64439b4caa5caa888a6d13e8b5f3a1eb790f8f671189353426252aa93ff3a38e  office-ooxml-0.1.0.tgz
f484056be8d8a849aa272360512007f1137c32d3d4dcb8f051a5a2750fb34900  office-pdf-0.1.0.tgz
b9cc969d571385a3b14420f8759949e523f2c7ee849f58bf97d836ae2be11629  office-react-0.1.0.tgz
77c31e9f711b98943bd53e6c6a899861d48e88f07eebfaf8074d9dca57ba4193  office-server-0.1.0.tgz
48e03516edecee84142df607592bb8f4357ef9b447a94ba1465abd63c3e9dcf6  office-sheet-0.1.0.tgz
1c0cd950be2b25f1bb011606b5eaebc3c3c6b6a13f5af4efe985911ccd76f6a7  office-table-0.1.0.tgz
```

On every revision repeat the empty dependency installation and execute the guide's actual signing and first-file scripts in an isolated folder. Substitute only the disposable Office endpoint. Verify the generated link, initial cells, formula, edit, save and fresh sign-in. Another identity must be unable to read the private sheet. Dispose of test keys and temporary storage on failure too.

The original review must require exactly one passing result for each of the installation and signed example cases, matched by path and full title. Reject a missing, failed, duplicated, skipped, renamed or relocated case and unrelated T10 tests. Passing both permits review by the owner. Never grant owner approval from an automated trial.

At `0c1f5090` both guide cases passed with 19 assertions, including refusal of a different signed user's read. The [review case](evidence/work-g1-0c1f5090-onboard.json) then exposed the hard-coded open result even with both cases present. At `2f0fb17f` the three original review suites passed all seven cases with 87 assertions. A complete run on the integrated revision and a separate unit 5.6 owner decision are still required.
