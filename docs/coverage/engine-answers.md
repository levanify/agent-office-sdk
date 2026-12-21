# N15 and GATE-532 · Compare calculated values across engines

Bun 1.5 is the server runtime. Build one browser-compatible bundle from the checked-in calculator fixtures and run the same ordered inputs in each runtime. Record the caller's actual Bun version, the browser-reported product versions and the JavaScriptCore framework build. A Bun process cannot supply a Node observation. Keep a separately launched Node comparison available to check the original N15 target without requiring Node for development, packaging or the product. The protected historical title remains in the test inventory.

The normal development run requires Bun and Chrome and exercises installed optional targets. Compare every bit string and formatted display value in order. Reject a missing or extra trailing answer, any changed value, fewer than 8,001 observations, a failed launch or a failed comparison. Record the count and SHA-256 digest per engine. The digest is for reporting. Compare actual answers directly.

A separate qualification run must report a hold when a requested comparison is absent. Keep Chrome, Firefox, actual Safari, Bun and the original Node comparison explicit. A standalone JavaScriptCore run cannot establish browser coverage. A browser executable on disk is insufficient without a successful run. Preserve the distinction between an unavailable comparison and a tested mismatch. Do not change any reference answers or relax the broader GATE-532 browser, device and host obligations.

Use the same private comparisons in the repository test and the standalone command. Reproduce Bun mislabeled as Node and missing browser evidence on the actual command. Exercise both incomplete and complete result sets with controlled inputs. An unavailable optional application must not trigger installation, changes to Safari settings or a network request.

## Running the comparison

Run `bun run test packages/checks/src/engines/same-answers.test.ts` for local regression coverage. The test uses `--available`. This mode requires Bun and Chrome, reports missing browsers and fails on differences in any engine it runs.

Run `bun --no-env-file --no-install packages/checks/run/engine-answers.mjs` for the full Bun and browser comparison. Exit 2 means a required target was missing. Any execution error or disagreement fails the run. Set `FIREFOX` to an installed Playwright-compatible executable when outside the detected locations. Supply `N15_SAFARI_PORT` only for an authorized local SafariDriver available on loopback. The command creates a separate session and closes it after reading the answers.

For the original Node comparison, set `N15_NODE` to the independent local executable and pass `--require-node`. An omitted Node comparator remains visible under `missing` even in the Bun-only workflow. Never count a missing comparator as a pass. Broader browser and customer release decisions remain independent.

## Local evidence on macOS arm64

The focused suite failed all three cases at `05e022e3`. Bun 1.5.0 reported `Node v26.12.1` through its compatibility version string. The only listed missing engine was Firefox, despite running a standalone JavaScriptCore shell. A controlled input with 8,002 reference values and 8,001 actual values yielded no differences.

At `5effb004` the same suite passed all three cases. The separate comparison with `--require-node` matched all 17,413 observations on Bun 1.5.0, Node 22.23.4, Chrome 159.0.8154.108 and JavaScriptCore 21624.5.1.11.3. Each ordered result had SHA-256 `719b89a0049039cd049b391ab04b37a8b3e26d619b05c1aba636bf04d1c9d0b7`. Exit 2 kept qualification open. No local Firefox executable was found and no SafariDriver port was supplied. Actual Safari and Firefox remain unverified.

This correction affects the checking harness. The calculator and its reference inputs are unchanged. The two added GATE-532 cases supply partial comparison evidence only. The product proof schema excludes checking code as an implementation, so this observed harness failure is recorded here separately.
