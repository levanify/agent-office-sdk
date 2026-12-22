# N02 per-model comparison counts

N02 and M04 extend WORK-G1. Keep the individual workbook targets in docs/capabilities.md:136 separate from the family totals in expanded-plan.md:529. On the same clean Git revision and the same ordered set of all known model digests, compare each attempted step with a full recalculation. Use the existing model-changes generator with 20 steps per chain. Begin at seed 1. A zero initial state repeats a single pseudo-random value. Stop before the random generator cycles.

Count only successful forward changes. The engine also compares after a refusal, a generated undo and a change that creates a loop and is immediately reverted. Record those counts separately and exclude all three from the 10,000 required per model. A surplus in a different model cannot cover a shortfall. Track the accepted edit families and require each model to exercise numbers, formula copying, names, steering, references, inputs into the model and circles. Keep the original runner, comparator and native requirements unchanged.

Accept only consecutive complete chains from one build. Validate per-seed assignment against the ordered model digests. Reject wrong results, intervening gaps, repeated seeds, altered model order, incomplete totals, invalid counts and unknown data. A failed or interrupted batch cannot contribute a partial run. Check the build and digest sequence again before saving a batch. Keep only synthetic examples in tests and aggregate observations in the private run files. A count pass supplies no native, owner or release decision.

Test an exact per-model boundary, a single short model beside an excess, refused and undone changes, interrupted or inconsistent chains, different builds or models and generator limits. Do not treat a missing checker as historical assertion evidence.

## Run and inspect

From a clean checkout with the original local workbook set, use `bun --no-env-file --no-install packages/checks/factory/model-check.ts --chains 12` to run the next 12 seeds. Respect the shared workstation scheduler. The batch command returns success when all requested comparisons match and the batch was recorded. A failed comparison reports its seed and model number without printing workbook content.

Run the same command without `--chains` to check the count floor. This exits with status 1 when any model is short or missing a required edit family. The private records under `.local/factory/n02/<commit>/` pin each seed to a model digest in the same order as the generator. A new Git revision starts a new run. Do not copy prior runs into the new directory. The status check reads stored batches without evaluating formulas.

The synthetic checks exercise resume, a 9,999 versus 10,020 imbalance, excluded steps, missing families, changed identities and invalid counts. The diagnostic 12-model trial at b0078251 ran the existing generator on seeds 0–11. All 240 comparisons matched. Of those, 48 were undo operations. Removing the ten forward comparisons at degenerate seed zero leaves 182 potentially eligible comparisons. That trial predates this checker and supplies no current receipt.

N02 stays open. The count is derived from successful requests followed by a matching recalculation. It cannot establish that every accepted request changed the file or that each dynamic reference function was individually exercised. Keep the count check separate from native and release qualification.
