export interface Protected {
  readonly what: string
  readonly why: string
  readonly paths: readonly RegExp[]
  readonly judges: boolean
}
export const protectedPlaces: readonly Protected[] = [
  {
    what: 'a spec, or which lines are done',
    why: 'They say what the product promises',
    judges: true,
    paths: [/^docs\//, /^(AGENTS|CLAUDE)\.md$/, /^packages\/\w+\/README\.md$/],
  },
  {
    what: 'an expected answer, or the code that loads, compares and reports them',
    why: 'Changing either makes a wrong result pass',
    judges: true,
    paths: [
      /^(?:packages\/checks\/(run|valid|src)\/|vitest\.config\.ts$)/,
      /^packages\/checks\/(package\.json|README\.md)$/,
      /-cases\.data\.ts$/,
      /\/(every-edit|every-refusal|function-cells)\.data\.ts$/,
    ],
  },
  {
    what: 'a lint rule, the map of places, a compiler setting or an exception',
    why: 'They are what stops the next mistake',
    judges: true,
    paths: [
      /^packages\/checks\/lint\//,
      /^tsconfig[\w.]*\.json$/,
      /^\.oxlintrc\.json$/,
      /^exceptions\.json$/,
      /^\.git(ignore|attributes)$/,
    ],
  },
  {
    what: 'the factory itself, or this list',
    why: 'It must not loosen its own limits',
    judges: true,
    paths: [/^packages\/checks\/factory\//, /^\.github\/workflows\//],
  },
  {
    what: 'a library or a command',
    why: 'We ship libraries to customers, and their licence must allow it',
    judges: true,
    paths: [
      /(^|\/)package\.json$/,
      /(^|\/)(bun\.lockb?|bunfig\.toml|pnpm-(lock|workspace)\.yaml|\.node-version)$/,
      /(^|\/)(node_modules|\.npmrc|\.pnpmfile\.cjs)(\/|$)/,
    ],
  },
  {
    what: 'a contract, or a limit on speed or size',
    why: 'Customers rely on them',
    judges: false,
    paths: [
      /^packages\/checks\/(contract|src\/(contracts|speed))\//,
      /^packages\/core\/src\/(actions|messages)\//,
      /\/public(\.docs)?\.ts$/,
      /\/limits\.data\.ts$/,
    ],
  },
  {
    what: 'sign-in, access, sharing or approvals',
    why: 'A mistake exposes files',
    judges: false,
    paths: [
      /^packages\/server\/src\/access\//,
      /^packages\/server\/src\/actions\/(share|decide|confirm|confirmations|waiting|draft-links)\.ts$/,
      /^packages\/server\/src\/store\/(access-change|approval|grant|link|member|together\/crowd|together\/sharing)\.ts$/,
      /^packages\/server\/src\/http\/(access-routes|caller|doors|people-routes|sharing-routes)\.ts$/,
      /^app\/src\/server\//,
    ],
  },
  {
    what: 'a change to the database',
    why: 'Old history must still open',
    judges: false,
    paths: [/^packages\/server\/migrations\//, /^packages\/server\/src\/store\/db\/migrate\.ts$/],
  },
]
export const entriesFolder = 'packages/checks/factory/mistakes/entries/'
export const mayBeAdded = [
  /^packages\/checks\/src\/(?!contracts\/|speed\/|factory\/)[a-z0-9/-]+\.ts$/,
  /^packages\/checks\/factory\/mistakes\/entries\/[a-z0-9-]+\.json$/,
] as const
export const judgedByItsCases = /^(packages|app|plugin)\/.*\.(test|cases)\.tsx?$/
export const testsThatDriveChrome = 'packages/checks/src/beside-chat/'
export const onlyChromeCanTell = [/^packages\/\w+\/src\/editor\//, /^packages\/react\//, /^app\/src\/web\//] as const
