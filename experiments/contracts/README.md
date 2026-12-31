# Can a script tell whether a release would break a customer?

A small test, run on 18 December 2026 with Zod, and again on 1 January 2027 with Effect 4.2.3. Every number is the same. It is evidence for [the plan](../../docs/contracts.md), not product code.

```bash
node experiments/contracts/run.mjs
```

Once: `npm ci` in `experiments/`. It takes about 5 seconds. The judge is [Ajv](https://ajv.js.org/), a separate library that checks values against a description.

| File | What it holds |
| --- | --- |
| `actions.mjs` | A first draft of the contract for all 13 actions |
| `compare.mjs` | Compares two contracts, and says what each difference does to customers |
| `run.mjs` | Tries to prove the comparison wrong |

The contract is written and printed with the product's own functions, which `../product.mjs` takes from `packages/core/src/define`. One rule in it is wider than it was: a date with a time may now say its time zone, as in the product.

| Question | Result |
| --- | --- |
| Does it judge planned changes as we would? | 71 of 71 |
| Can a client with last year's description read what we add later? | Yes. 2,121 replies of a newer server fit the old description, with new words, new fields and new kinds of content |
| Can our new server read what an old client sends? | Yes. 2,864 requests that fit the old description fit the new one |
| When it says "safe", is that true? | It said so for 1,879 of 8,000 different random changes. Ajv tried values against both versions and rejected none. In all it tried 159,138 values: 80,040 that customers might send and 79,098 that we might |
| When it says "breaking", is that true? | It said so 5,800 times. Ajv found an example for 5,359. In 49 we stop sending something, which no description can show. The other 392 are only caution |
| Does it admit what it cannot judge? | Yes, 321 times |
| Does it notice a contract that leaves no room to grow? | 22 of 22 ways |
| Does each kind of reply have to hold what belongs to it? | Yes. 21 of 21 replies, good ones and ones that are empty or wrong, are told apart |
| Can we be strict with ourselves and open to customers? | Yes. Each reply has a strict form that our server must keep to, and an open one that we publish. 6,420 random replies fit the strict one, and all of them fit the open one. Another 43,464 fit only the open one, which is what leaves room to grow |
| Does a new field in a reply break an MCP client that saved the old description? | Yes, if the description is written the usual way. No, if it is open |
| Can old customers keep an old form while our own code knows only the newest? | Yes, in an example with three versions: 3 recorded requests, and 1,500 random ones that the old versions allowed. A converter broken on purpose is noticed |

**It still misses several kinds of change.** Reviewers found them in the last rounds, such as a private field that belongs to no kind of reply. They are in [known-gaps.md](../../docs/known-gaps.md), for unit 0.1.

**The first version was wrong.** It called several breaking changes safe: a new word in a fixed list, a renamed word, a rule beside a choice, and anything inside the edits themselves. Both reviewers showed examples. A later version still skipped two things it did not know, a fixed value of `false` and a description that is just `false`. Now it first checks that it knows every word, all the way down, and compares only then. The planned changes include each of these examples, and the contract holds the edits and replies in full.

**What this does not show.**

- The random changes cover the kinds of input we use: text, numbers, words, lists, objects, nested objects and choices. If a contract uses anything else, the script says that it cannot judge it.
- It holds 6 of the 116 edits, one of each shape.
- Random tries cannot prove that the comparison is always right.
- A changed default or a reworded description is found by comparing, so only the planned changes test those.
- The contract is a draft. Nothing answers to it yet.
- The MCP client's behaviour was read in its code. The test repeats the same check with our own schemas and Ajv, not with the client itself.
