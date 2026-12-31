# Strict TypeScript

What others recommend for strict types, what we tested ourselves, and what we decided. Researched on 18 December 2026.

**In short:** use TypeScript 7.1.2 with every strictness option on. That is only half of it. We wrote 24 small programs that pass every option and still give a wrong answer when they run. Nine are stopped by our own lint rules, which we have shown. Eleven are left to Oxlint, which has not run yet. The way we build the code stops 2, and nothing stops the last 2.

## Which version

[TypeScript 7.1](https://devblogs.microsoft.com/typescript/announcing-typescript-7-1/) is the latest stable version. Version 7.1.2 came out on 17 December 2026. Three things in it matter to us:

| What | Why it matters |
| --- | --- |
| It is a new compiler, written in Go, and [8 to 12 times faster](https://devblogs.microsoft.com/typescript/announcing-typescript-7-0/) on full builds | An agent can check everything after each change |
| 7.1 has an interface for tools. 7.0 had none | Our own lint rules and tests can use the same compiler. All of them now do |
| `strict` is on by default since 6.0, and several old options are gone | Our settings get shorter |

Version 7.1 is also stricter about one kind of conditional type. None of our types was affected.

We fix the exact version. A new version of TypeScript is a change of its own, with every check run on it, because a new version may find new errors.

## What others recommend

| Source | What we take from it |
| --- | --- |
| [The "strictest" shared settings](https://github.com/tsconfig/bases/blob/main/bases/strictest.json) | All of them. We add six more |
| [Matt Pocock's TSConfig cheat sheet](https://www.totaltypescript.com/tsconfig-cheat-sheet) | `noUncheckedIndexedAccess`, `noImplicitOverride`, `verbatimModuleSyntax`, `isolatedModules` and `moduleDetection: force` |
| [typescript-eslint's strict rules that use types](https://typescript-eslint.io/users/configs/) | All of them, through Oxlint, and seven more that are not in that set |
| [Google's style guide](https://google.github.io/styleguide/tsguide.html) | No casts without a reason, no functions that only promise a type, and written types on what a module exports |
| [Seven ways in which TypeScript is wrong](https://effectivetypescript.com/2021/05/06/unsoundness/), by the author of Effective TypeScript | Each way became one of our 24 programs |

**Where we differ from Google:**

- Google allows a cast when a comment explains it. We allow neither. An agent will always find an explanation.
- Google advises against `#private` fields, because they are slow when converted for old browsers. We do not convert, and need them. `private` disappears when the code runs, and `#` does not. It is also what stops a look-alike object from passing as the real thing.

## The options

Each mistake compiles without its option, and is refused with it. Some options only make sense together, such as the two about unused names, and were tested together.

| Option | The mistake it stops |
| --- | --- |
| `strict` | Using a missing value as if it were there |
| `noUncheckedIndexedAccess` | Row 99 of a list that has 3 |
| `exactOptionalPropertyTypes` | Mixing up "no label" and "the label is nothing", which differ once saved |
| `noPropertyAccessFromIndexSignature` | A misspelled name in a list of names |
| `noImplicitReturns` | One path that forgets to answer |
| `noFallthroughCasesInSwitch` | One case running into the next |
| `noImplicitOverride` | Replacing a method without knowing it |
| `allowUnreachableCode: false` | Code that can never run |
| `allowUnusedLabels: false` | A forgotten `return` |
| `noUnusedLocals`, `noUnusedParameters` | A result or an input that is ignored |
| `noUncheckedSideEffectImports` | Importing a file that does not exist |
| `erasableSyntaxOnly` | Syntax that makes code of its own, such as `enum` |
| `verbatimModuleSyntax`, `isolatedModules` | An import that looks like code and is only a type |
| `types: []`, and no browser in `lib` | An engine that reaches for the page, the disk or the network |

**`skipLibCheck` stays on in the engines, for a reason.** Effect's own declarations name `AbortSignal` and `URL`, which an engine does not have. So the engine cannot check them. The app, which has the browser in view, checks all of them once.

**`isolatedDeclarations` stays off.** It asks for a written type on everything exported, and [Google requires that](https://google.github.io/styleguide/tsguide.html#exported-api). We would have to write the type of every schema by hand, beside the schema. Then the two can differ, which is the mistake that schemas exist to stop. Its benefit is faster builds, and ours take under a second.

## What passes every option and is still wrong

`node experiments/typescript/run.mjs` compiles each of these with every option on, runs it, and confirms that the answer is wrong. Only the two options about unused names are off here, because such a small program has names that nobody uses.

| What goes wrong | Who stops it |
| --- | --- |
| Outside data gets any type you like | Our `no-type-escape` |
| Your own type guard is believed, whatever it checks | Our `no-type-escape` |
| A cast turns text into a number | Our `no-type-escape` |
| A method accepts less than it promises | Our new `sound-types` |
| A readonly value is changed through another name | `sound-types` |
| A list of one kind receives another kind | `sound-types` |
| A check is forgotten after a call | `sound-types` |
| A function has several signatures, and its body keeps none | `sound-types` |
| Something is declared and does not exist | `sound-types` |
| A reply from the network counts as anything | Oxlint: `no-unsafe-assignment` |
| `Array.isArray` makes a list of anything | Oxlint: `no-unsafe-return` |
| **Zero counts as missing** | Oxlint: `strict-boolean-expressions` |
| **A rate of zero is replaced by the default** | Oxlint: `prefer-nullish-coalescing` |
| **Numbers are sorted as text**, so 10 comes before 9 | Oxlint: `require-array-sort-compare` |
| "Revenue was [object Object]" | Oxlint: `restrict-template-expressions` |
| A save fails, and nobody waited for it | Oxlint: `no-floating-promises` |
| A slow function is passed where nobody waits | Oxlint: `no-misused-promises`, `strict-void-return` |
| A method loses its object | Oxlint: `unbound-method` |
| A new kind of cell is added, and one place forgets it | Oxlint: `switch-exhaustiveness-check` |
| A copy with `...` loses its methods | Oxlint: `no-misused-spread` |
| Two classes that look alike are taken for each other | Every class that stands for a right has a `#` field |
| A division gives "not a number" | Amounts have their own type, which refuses it |
| A misspelled optional field, passed by name | **Nobody.** Our schemas refuse it when data comes from outside. Inside the code we keep optional fields few |
| An optional field that holds something else | **Nobody.** It needs an unusual detour between two types of our own |

The three in bold matter most in finance. Zero is a real number there, and the usual shortcut `if (amount)` treats it as missing.

**What `sound-types` asks for.** Every field in a type is `readonly`. A method in a type is written as a field that holds a function, because [TypeScript checks the inputs of those properly](https://www.typescriptlang.org/tsconfig/#strictFunctionTypes) and not those of methods. A function has one signature. Nothing is declared without being there. When we rewrote three of the programs this way, the compiler itself refused them.

We ran it on our own draft types, and it found 75 places. All but three are changed now. Those three make the types for our IDs, text and amounts. They are in the one file that is allowed to do so. Oxlint has a rule for the methods, `method-signature-style`, and none for the rest.

## Do types have to be written twice?

Our plan asked agents to write out the type of every edit, because the old compiler ran out of memory without it. **That is no longer needed.**

| What was compiled, with TypeScript 7.1.2 | Types inferred | Types written out |
| --- | --- | --- |
| One package of 100 edits | 0.2 s, 87 MB | 0.2 s, 87 MB |
| 300 edits in 10 packages, in one go | 0.4 s, 318 MB | 0.2 s, 218 MB |
| 900 edits in 30 packages, in one go | 1.2 s, 786 MB | 0.5 s, 513 MB |
| 3,000 edits in 30 packages, in one go | About 4 s, 2,440 MB | 1.5 s, 1,530 MB |
| An app that uses 100 built packages of 100 edits | 0.2 s, 223 MB | 0.2 s, 218 MB |

The plan has 116 edits. So the type of an edit comes from its schema, and only functions that a package exports have their result written out. The edits here are simple. Real ones will cost more, so unit 0.1 sets a limit and CI measures it.

## Customers have their own TypeScript

An SDK is compiled by people with older and less strict settings. We built the declarations of our draft types as we would publish them, and compiled a small customer project against them with TypeScript 5.9, 6.0 and 7.1. Each ran with settings as strict as ours, with only `strict`, and with `strict` off. In all nine, correct use compiles, and an address in place of a row ID is refused. `node experiments/typescript/customer.mjs` repeats it, and CI will run it for every release.

## What is not proven

- **Oxlint has not been run here.** The table names its rules from [its documentation](https://oxc.rs/docs/guide/usage/linter/type-aware.html), which lists all of them as working. Its default engine is built on TypeScript 7.0.2, and [a second one](https://oxc.rs/docs/guide/usage/linter/type-aware.html) on 7.1. Unit 0.1 installs it and runs the same 24 programs.
- **Our list of holes is not complete.** It covers what others have written down and what reviewers found. A new one becomes a program in the list first, and a rule second.
