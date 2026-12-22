# N15 and GATE-532 runtime evidence

The original [N15 criterion](../capabilities.md) includes Chrome, Firefox, Safari and Node. Bun is the current server. Keep the [existing development and qualification paths](engine-answers.md) and run the same synthetic inputs in each available runtime. Node remains an independently launched reference executable. The application, packaging, CI and development commands continue to run on Bun without Node.

## Acceptance

1. In the comparison report, list the engines required for the requested qualification mode. Also give an explicit independent N15 verdict. It requires a match from the server and all four original comparison targets even if the selected mode does not require Node.
2. An observation identifies a product and its version. A bare name, blank version, another engine name or an unavailable version cannot establish a match for the named target. Compare complete ordered answers. Preserve the minimum sample size and the exit rules for a mismatch or missing required target.
3. Test cases with deliberately constructed labels exercise the checker alone. Record real product version metadata, answer counts, ordered result digests and the revision used for the independent comparison separately. Report which installed browser distribution actually ran. Never substitute the JavaScriptCore shell for Safari or Bun's compatibility string for Node.
4. Leave browser automation settings untouched. Use an authorized local SafariDriver only when available. Lack of a session leaves N15 open. Browser and device qualification for GATE-532 requires additional evidence beyond these calculation observations.

## Results

The isolated regression revision `f8b4f709b0805aecf75ce66ed880f33d5f764f32` failed both new cases. A report with all modern browser results but no Node had only the browser verdict. A label consisting of Safari and a space satisfied the old prefix comparison and yielded an empty missing list. The [checker](../../packages/checks/src/engines/engine-comparison.ts) now requires a numeric version and records both the requested qualification targets and `originalQualified`. The [controlled cases](../../packages/checks/src/engines/runtime-identities.test.ts) passed all 15 assertions after the change, including the last-value mismatch. Strict server types, lint and formatting passed. This is a harness correction and supplies no implementation receipt for the calculator.

The [independent comparison](evidence/n15-runtime-e1eb4813.json) ran on clean `e1eb481380dab7a3e6a275849eb5477f6562d6e0` with `--require-node`, a separate `N15_NODE` executable and the local Playwright Firefox supplied through `FIREFOX`. It compared all 17,413 ordered observations per runtime, including numeric bits and display strings. No differences occurred. The report includes the common digest and the installed package metadata. Chrome and Firefox reported versions matching their respective app bundles. The repository run repeated the comparison in available mode and passed five tests across two files with 41 assertions.

| Runtime | Measured version | Disposition |
| --- | --- | --- |
| Bun | 1.5.0 | Server baseline |
| Node | 22.23.4 | Independent original reference |
| Chrome | 159.0.8154.113 | Isolated Chrome session |
| Firefox | 162.0.1 | Playwright Firefox build 1589, packaged as Nightly |
| JavaScriptCore | 21624.5.1.11.3 | Supplemental standalone shell |
| Safari | No result | Installed Safari 27.2, no authorized SafariDriver port supplied |

## Remaining evidence

The required comparison exited 2 with Safari as the only missing target. Both qualification verdicts were false. The previous driver attempt recorded disabled remote automation. This run made no settings change, used no personal tabs and made no Safari request. Once an authorized SafariDriver is available on loopback, set `N15_SAFARI_PORT` and repeat the [strict comparison](engine-answers.md#running-the-comparison) with both reference executables on the release candidate. Require no missing targets, matching observations and a true original verdict. Retain the actual Firefox distribution with the result. GATE-532 still requires the separate browser, device, accessibility and embedding trials.
