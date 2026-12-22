# N15 and GATE-532 runtime evidence

The original [N15 criterion](../capabilities.md) includes Chrome, Firefox, Safari and Node. Bun is the current server. Keep the [existing development and qualification paths](engine-answers.md) and run the same synthetic inputs in each available runtime. Node remains an independently launched reference executable. The application, packaging, CI and development commands continue to run on Bun without Node.

## Acceptance

1. In the comparison report, list the engines required for the requested qualification mode. Also give an explicit independent N15 verdict. It requires a match from the server and all four original comparison targets even if the selected mode does not require Node.
2. An observation identifies a product and its version. A bare name, blank version, another engine name or an unavailable version cannot establish a match for the named target. Compare complete ordered answers. Preserve the minimum sample size and the exit rules for a mismatch or missing required target.
3. Test cases with deliberately constructed labels exercise the checker alone. Record real product version metadata, answer counts, ordered result digests and the revision used for the independent comparison separately. Report which installed browser distribution actually ran. Never substitute the JavaScriptCore shell for Safari or Bun's compatibility string for Node.
4. Leave browser automation settings untouched. Use an authorized local SafariDriver only when available. Lack of a session leaves N15 open. Browser and device qualification for GATE-532 requires additional evidence beyond these calculation observations.
