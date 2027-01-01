# What does strict TypeScript stop, and what does it miss?

A small test, run on 18 December 2026 with TypeScript 7.1.2, and again on 1 January 2027, when the core types moved from Zod to Effect 4.2.3. Every result is the same. It is evidence for [the decisions on types](../../docs/research/typescript.md), not product code.

```bash
node experiments/typescript/run.mjs
```

```bash
node experiments/typescript/customer.mjs
```

Once: `npm ci` in `experiments/`. Each takes a few seconds.

| Question | Result |
| --- | --- |
| Does each compiler option earn its place? | Yes, all 16. Each has a mistake that compiles without it and is refused with it |
| What still goes wrong with every option on? | 24 small programs. Each compiles, runs and gives a wrong answer |
| Who stops those? | Our own lint rules stop 9, and the test runs them. Oxlint has rules for 11. The way we build the code stops 2. Nothing stops the last 2 |
| Can customers with an older TypeScript use our types? | Yes. Right use compiles and wrong use is refused with 5.9, 6.0 and 7.1, each with three sets of options |

**Two of the 24 matter most in finance.** A price of zero is taken for a missing one, and a list of numbers is sorted as if they were words, so 100 comes before 20.

`run.mjs` holds each program beside the name of what stops it. If a program stops compiling, starts giving the right answer, or is no longer refused by our own rule, the run fails.

## What this does not show

- **Oxlint has not run.** It is not installed on this Mac. Its 11 rules are named from its documentation, and unit 0.1 runs them on the same programs.
- **There are more than 24 ways to go wrong.** These are the ones that others have written down, and those that our reviewers found.
- The customer's project is a few lines long. It needs `effect` as well now, to read an ID with `Schema.decodeUnknownSync`.
