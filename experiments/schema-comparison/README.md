# Do the schemas say the same with Effect as they did with Zod?

Evidence for the move of 1 January 2027, not product code. Once: `npm ci` in `experiments/`.

```bash
experiments/schema-comparison/run.sh [part of a name] [how many of each kind]
```

`old.mjs` loads every file of the last commit with Zod and writes down, for each schema at the top of a file or inside an exported
object, its JSON Schema (input and output) and its answer to generated samples: right ones, each field missing, unknown fields, each
field with wrong values, and values at and beyond each limit. `new.mjs` asks the same of this tree. It fails if one sample is accepted
now and was refused, or the other way round.

What it does not look at: five files that need a page or a Linux host, the files that start a program, schemas made inside a
function, and texts that only a pattern of its own accepts, where no right sample was found. Of a field of a field, not every wrong
value is tried: the samples of a schema stop at 500.
