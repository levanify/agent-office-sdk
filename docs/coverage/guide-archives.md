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
