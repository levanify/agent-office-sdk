import { fingerprint, original } from './protected.ts'
import { evolve } from './action-contracts.ts'
import { readFile, readdir } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { commands, drift } from './commands.ts'
import { surface } from './assess.ts'
import { isOut, movedOutAt } from './moved-out.ts'

export { fingerprint, original }
const words = Schema.Trim.check(Schema.isMinLength(1))
const identity = Schema.String.check(Schema.isPattern(/^[A-Z][A-Z0-9_-]+$/))
export const specification = taking({
  id: identity,
  parents: Schema.Array(identity),
  family: Schema.Literals([
    'Benchmark',
    'Additional',
    'Extension',
    'Shared',
    'Work',
    'Formula',
    'Plot',
    'Chart',
    'Chat',
    'Lifecycle',
    'Command',
    'Route',
    'Office',
    'Reliability',
  ]),
  operation: words,
  purpose: words,
  inputs: words,
  outputs: words,
  acceptance: words,
  route: Schema.Literals(['edit', 'fetch', 'job', 'session', 'governed']),
  lines: Schema.Array(Schema.Int.check(Schema.isGreaterThan(0))),
}).check(
  Schema.makeFilter(
    (entry) => {
      if (entry.family !== 'Route') return true
      if (entry.id === 'ROUTE-ALL') return entry.route === 'fetch'
      return entry.id === 'ROUTE-' + entry.route.toUpperCase()
    },
    { message: 'Use the policy matching the operation in the route contract' },
  ),
)
export const commandPins: ReadonlyMap<string, string> = new Map<string, string>([
  ['CMD-DECK-ADD-INK', 'ebe3bef9a04c41366f6d9a82eedf699ae6f58f67838a6fd5d388adcd1f0d76fd'],
  ['CMD-DECK-APPLY-PROOFING', 'fb33acf6d59f33fc5b33ab75d12e99ca27282f28a571fa02ee8dd858dfa0a500'],
  ['CMD-DECK-COPY-FORMAT', '2a8dbb57872dd2e1e37fdb0c4b20d05dfda801757ceb94a7b0170786bd455ab3'],
  ['CMD-DECK-MOVE-PARAGRAPHS', 'eff6431577e74dd771ff909946e18e114da6da5ac8b61fc0dea97cccc14ce13c'],
  ['CMD-DECK-SET-BUILDS', 'c4e1f7ce40f95f8fa32772d53e091bb0dd0f92a930e113060e04eb12e447b2dc'],
  ['CMD-DECK-SET-DESIGN-LAYOUT', 'a881dbbc0b1bcb991a6a20430ae484973e251f264a5e5e76741b488cfd3f64b5'],
  ['CMD-DECK-SET-DIAGRAM', '4ba6257d06a9b99ad5ef9f397331b6cfda225930d6eb0e6103db0fe2a5cdcd37'],
  ['CMD-DECK-SET-MEDIA', 'c9ebb688204ed3921da03f85c5f4676bcfaac3099e31ff48d088ca6eb3e9528b'],
  ['CMD-DECK-SET-MODEL-VIEW', 'cb017190607dfeb367a4a926a6f5e3b2867bc7af893e4f328b5b29069b14d800'],
  ['CMD-DECK-SET-NAVIGATION', '71dd9600591a74e3b81c3c1c7d6b0a3082e017d367c8b5f53e448a17c478d810'],
  ['CMD-DECK-SET-OBJECT', '4a5ea168dc40ccbc020d7a3e6ce90387a30588e0b213ac4efcb8725650f55f50'],
  ['CMD-DECK-SET-SECTION', '0d9b8d4d4de081a2a523cade03f401c2a78c9b9ab4b23003e433a41d821ad100'],
  ['CMD-DECK-SET-SHAPE-PATH', 'ac04044f258a205fe894a0e397659ef6eaa21209462d01c803dffb7d7b5b7fed'],
  ['CMD-DECK-SET-SHOW', '8269a9c93d861b3da8e1b4dda67c1294e4e2a0eaf2616fdee6634a72f8f67e68'],
  ['CMD-DECK-SET-SLIDE-NUMBERS', '8241582a4b46d0865ca401f90dcc0f477926e9baf9a7bbb25eacd1957175ce9d'],
  ['CMD-DECK-SET-SLIDE-SIZE', '23c856e9bc6d4526c0762e2a7128183db8df927ecc49eb028d58d59d0d30456b'],
  ['CMD-DECK-SET-THEME', 'f05ef735d707422419c5d020ff344dc9bdc94afff4441c580b56c47248c43823'],
  ['CMD-DOCUMENT-BOOKMARK', '19966f1b3b76e634e29100613ffde3c852e483aa784111d3817e33def8a71ba2'],
  ['CMD-DOCUMENT-BUILDING-BLOCK', '5ca69e7c052e0516e06a028f85fdaf6642b206603b66f6674c2e1cc477acfc64'],
  ['CMD-DOCUMENT-CONTROL', 'bc865852090ba8d4bb9a6e43c0b50385b37383714a45fda9d24d73f94002e95d'],
  ['CMD-DOCUMENT-DIAGRAM', '1a883c9b1fb7dc6daaad45a1307aee05798526bc38bbe6f0bee535e113ac7f31'],
  ['CMD-DOCUMENT-DRAWING', 'd33c143631c5eb168d50a39f2987a8c40e9fb31828f43d409e39336a34d1a2db'],
  ['CMD-DOCUMENT-ENDNOTE', '3e037ef1bb328ce9c380c6ab719d392505703bdb76ba283762fb9ec46da8a13f'],
  ['CMD-DOCUMENT-EQUATION', 'deebdb71582e93fe074e6d54bf7ff3fb94e4b99b89196efa38837005a4c4e939'],
  ['CMD-DOCUMENT-FORM', 'be4df82b32523845280205eea5587b5c051918350696744ce01895e8412f6762'],
  ['CMD-DOCUMENT-POPULATE', '580cc74e08dbf7f5d39860516327c95181d4717bafa9f019fd6d1999bcfb7fe6'],
  ['CMD-DOCUMENT-SET-SUBJECT-INDEX', '82e417b3034456540c5b761679fc2cfa515a0e771bec9145d9b35d99eeccf717'],
  ['CMD-DOCUMENT-UPDATE-WORD-FIELDS', '4b511d5801af9b630020edabbaba08476d7c3df4cd0864008ac4cb018bfd1750'],
  ['CMD-PDF-ADD-PAGE-PICTURE', 'e229ed9774b0d8cc255ec8697f230d57d1490975cea020d990a030c0e51e9c04'],
  ['CMD-PDF-ADD-PAGE-TEXT', '44cbd4154e0450681e19bb84950efb5eb44e9eb713b5ead92a07f20765eab239'],
  ['CMD-PDF-BATES', 'c9bcb672b691cba0517a4168ec163fee09979e247737ad00d431381c1ea26a16'],
  ['CMD-PDF-DELETE-PAGES', 'e4ab63dbeb17fa007cd2a49b6d23862a946cdfca946c4693c98d75bf02de3d9b'],
  ['CMD-PDF-EDIT-PAGE-PICTURES', 'daedb3bad077de026ea2545661b675243a72a775a3c0fea528ef6f7ac4ddaedd'],
  ['CMD-PDF-EDIT-PAGE-TEXT', '3db7c3ab1c181cda7db5c8b0d5366279467826bf7ffc32cfc488ea8c358a9eff'],
  ['CMD-PDF-EDIT-TEXT', '6ff7546d7a96f713d9ba2046d78deea725c5d3e1a45627a63d5cb4455099cd88'],
  ['CMD-PDF-FILL', '88f135f89362d27af6da6f68fe9b4a0a9d965bdba6d8e2a742878740e811786e'],
  ['CMD-PDF-FORM-FIELD', '36a4fa34c31996c611269a3a6a932da93b7ea37ad1f91d4bfd5a8ef0e571a5d9'],
  ['CMD-PDF-HIGHLIGHT', '8c03c3d669a31dcb8b57fbf21a29aa02a54ddc4084874acd65c978cc086085a7'],
  ['CMD-PDF-IMAGE-CROP', 'edd871cf8ad90b6125d371a048967e31d1a7d60bd2c90028c3c785b3a353e7c1'],
  ['CMD-PDF-IMAGE-ORDER', '387c304da7723adaf76d07d97961a1dbc3820bbea9ce4d10f957df5d49fc63d4'],
  ['CMD-PDF-IMAGE-ROTATION', '2ded10f492ed10fd31b97d4eea4bda610a10972f39975699e4a66a6ee1111e32'],
  ['CMD-PDF-INK', '1653c299b83c006ff70588f5076a54cb68ed057a20116910a7934a8b1be99768'],
  ['CMD-PDF-INSERT-IMAGE', '9047de7fa49cfde8fb0838a36888203fe463091005897e621409176f7a4f793b'],
  ['CMD-PDF-INSERT-PAGE', 'dfa586cf46f497200760f777d4a86e3a21766dc1dbe6a7eb8ab145774eb53d57'],
  ['CMD-PDF-MOVE-PAGES', 'da37e216272f0c251f8fd33a819da2cfb85f57fc929876481c17eb1e239a5661'],
  ['CMD-PDF-PAGE-BOXES', 'a0d890234f0b1e9b5b93befd11bc7b3bc059a929b355cdcacdab140644f796ca'],
  ['CMD-PDF-PAGE-FURNITURE', 'bcbfc58a283c8c6445bdee4bbf7a45acaa4eb25611d76fa3c98b084aa15c0c20'],
  ['CMD-PDF-REMOVE-ANNOTATION', '41d3d374ebc040af43999e3f60922a096b99fa6d170a8d5e20e8481ca18ecc9e'],
  ['CMD-PDF-REPLACE-PAGE-TEXT', '76ea6dd970d01c36249c969ef1b24b8e09be0cfae1179c8e0ffb2198de193730'],
  ['CMD-PDF-REPLACE-TEXT', '0cb319ba9d7d9e2c27fa64eed897e5bb88736f7f3ec96b167596c47f4df27212'],
  ['CMD-PDF-REPLY-ANNOTATION', '7aae3d0174393ed797476a2ca7dfff034b274fee1d58faf449bfca72725b32dd'],
  ['CMD-PDF-REVIEW-ANNOTATION', 'a12b8d54e3dac42ab48db1146f679995fc9df12f300647ec541852f047df4275'],
  ['CMD-PDF-ROTATE-PAGES', '9a52a9dfd67c0d3ed9c522639777b319689c42ddfdb8b6835cb34f041ff881ef'],
  ['CMD-PDF-SET-IMAGE-BOUNDS', 'd32a7257fc3efe3d5deb9afde8ee22c2bcb47457c7a22c0955895514c3e50e86'],
  ['CMD-PDF-SET-LAYER', '38c5a58571f6e5ebf332d76b517cdd108665dda3f2cd466c300e3ceec3772f94'],
  ['CMD-PDF-SET-PDF-LINK', '301a85c4e534ea739b8cdca87f005141ad5858c9513866532b4a8d61af20facb'],
  ['CMD-PDF-SET-TEXT-BOUNDS', '4a1f38136772e20db9e70091cbff265c4b3c6a3d880d853dbf4d8894377e5e77'],
  ['CMD-PDF-SET-TEXT-BOX', '655cb891d33c691dfea030f850e195ff5e81d536bb640383a5458bdc30c7bc06'],
  ['CMD-PDF-SET-TEXT-STYLE', '9d5c84bae92f55558ec0c7dcafbb7f82a246e6bd209ae2d52e4712ff0387f67e'],
  ['CMD-PDF-STAMP', '1bab6be73fd0b783d850050e2d82d1ea0ec74842d7902e0ade944148a6b16336'],
  ['CMD-PDF-STRIKE', '502bf034dea73661ebe6f636781b36dc508f15b8f90af6823b7b7c6f6e1116e2'],
  ['CMD-PDF-UNDERLINE', '626fd3a34b2ee1629dd550431c9e8b580c23463cf4b2b32f44c5e32921ac5087'],
  ['CMD-PDF-WATERMARK', 'b2c73b4b9b9dd143d018616f4aa5f8bc81e8147fdf7b998769100ce365788956'],
  ['CMD-RECORDS-FREEZE-BASELINE', 'd2b901c1a53b7ed9434b76ac87ae63156e576da02f916f1b1f59425f3a51dee0'],
  ['CMD-RECORDS-SET-DEPENDENCIES', '527af7aa12e0e6c06800b225762ee9cd7cbf1c9ed15981149bdc9e0f174ec130'],
  ['CMD-SPREADSHEET-MOVE-CHART-TO-SHEET', '6acff5c144073194dd5bb4b6119319fe964909a2a12b5c715abfee0f0d0ce5be'],
  ['CMD-SPREADSHEET-RANGE-POLICY', '589a80b0ec4afeae53c9f455ad6ac5140a394f7d077f4bd06a80ae389b2e9aa5'],
  ['CMD-SPREADSHEET-RECORD-OPERATIONS', 'a4f740f825b27b773a9e97626c6dd38d500e7901476301b4af888c062cc3e704'],
  ['CMD-SPREADSHEET-SET-CELL-WATCH', 'da703d9125a0238c3d46cb76f801aa9a02f6042dd14acaf7f8b4e4d66c314a3f'],
])

async function additions(repository: string, initial: readonly (typeof specification.Type)[]) {
  const directory = join(repository, 'docs/coverage')
  const files = (await readdir(directory)).includes('commands') ? await readdir(join(directory, 'commands')) : []
  const parents = new Set(
    initial.filter((row) => row.family === 'Benchmark' || row.family === 'Additional').map((row) => row.id),
  )
  const result = []
  for (const file of files.sort()) {
    const id = /^([A-Z][A-Z0-9_-]+)\.json$/.exec(file)?.[1]
    if (id === undefined || !id.startsWith('CMD-') || !commandPins.has(id))
      throw new Error(file + ' unregistered command')
    const text = await readFile(join(directory, 'commands', file), 'utf8')
    if (fingerprint(text) !== commandPins.get(id)) throw new Error(id + ' changed specification')
    const entry = Schema.decodeUnknownSync(specification)(JSON.parse(text))
    const features = entry.parents.filter((parent) => parent !== 'ACTION-EDIT')
    if (
      entry.id !== id ||
      entry.family !== 'Command' ||
      !['edit', 'governed'].includes(entry.route) ||
      !entry.parents.includes('ACTION-EDIT') ||
      features.length === 0 ||
      features.some((parent) => !parents.has(parent)) ||
      entry.lines.length === 0 ||
      new Set(entry.parents).size !== entry.parents.length
    )
      throw new Error(id + ' requires an edit contract and its roadmap parents')
    result.push(entry)
  }
  if (result.length !== commandPins.size) throw new Error('Missing pinned command specification')
  return result
}

const policies = {
  edit: 'Resolve stable targets on the read revision. Apply atomically with an inverse. Refuse stale dependencies, retry once per change ID and verify redo after reconnect.',
  fetch:
    'Read a single authorized revision through the last page. Preserve ordering and revision, refuse invalid cursors and never modify history.',
  job: 'Deduplicate by request. Validate limits before expensive work, support cancellation and resume, and publish only a complete validated result.',
  session:
    'Require a live scoped lease. On revocation or expiry stop and refuse. Keep private selection separate from persisted content. Deduplicate replayed commands.',
  governed:
    'Check current authority and bind approval to exact inputs. Reject replay after policy or revision changes. Expose irreversible effects before consent and record an audit event.',
}
export async function scopeAt(repository: string) {
  const [raw, plan] = await Promise.all(
    [
      'specifications.json',
      'expanded-plan.md',
      'baseline.csv',
      'original-functions.txt',
      'progress.csv',
      'charts.csv',
    ].map((file) => original(repository, file)),
  )
  const lines = (plan ?? '').split('\n'),
    starting = Schema.decodeUnknownSync(Schema.Array(specification).check(Schema.isMinLength(1)))(JSON.parse(raw ?? ''))
  const entries = evolve(
    [...starting, ...(await additions(repository, starting))],
    [
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'records-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'contact-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'checklist-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'board-place-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-reader-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'joint-inspection-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'scalar-refresh-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'navigation-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'governed-grid-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'range-inspection-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'picture-filters-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'folds-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'image-rotation-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'grouped-records-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'board-stacking-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-page-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'details-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'barcode-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'designs-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'kanban-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'sections-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'model-views-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'grids-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'numbers-links-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'object-places-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'spill-wrap-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'board-schedule-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'delimited-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'layers-paragraphs-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'drawing-format-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'text-stories-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-navigation-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'word-diagrams-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-reading-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'cell-steps-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'morph-pair-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-fit-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'linked-views-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-workflows-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'audio-equations-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-xls-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'brainstorm-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'annotation-controls-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'rooms-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'binary-book-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'saved-forms-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'document-presence-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'document-copies-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'first-release-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'moved-out-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-content-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'agent-access-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'large-models-action-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-height-action-revisions.json')),
      ),
    ],
    [
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'series-order-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'joint-inspection-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'scalar-refresh-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'navigation-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'governed-grid-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'picture-filters-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-page-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'details-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'designs-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'kanban-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'quartiles-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'grids-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'spill-wrap-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'drawing-format-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'text-stories-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-reading-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'morph-pair-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-fit-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'linked-views-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-workflows-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'audio-equations-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-xls-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'annotation-controls-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'rooms-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'saved-forms-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'first-release-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'chart-kinds-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-content-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'agent-access-edit-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'large-models-edit-revisions.json')),
      ),
    ],
    [
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'joint-inspection-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'navigation-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'picture-filters-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'folds-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'image-rotation-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'slide-page-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'designs-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'delimited-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'catalog-copy-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'text-stories-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'word-diagrams-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-fit-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-workflows-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'audio-equations-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'page-xls-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'brainstorm-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'annotation-controls-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'rooms-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'binary-book-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'saved-forms-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'document-presence-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'document-copies-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'first-release-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'document-catalog-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'moved-out-wording-revisions.json')),
      ),
      ...Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(
        JSON.parse(await original(repository, 'pdf-content-wording-revisions.json')),
      ),
    ],
  )
  const moved = await movedOutAt(repository),
    stays = entries.filter(({ id }) => !isOut(moved, id))
  const errors = drift(
    commands(),
    stays.filter((one) => one.family === 'Lifecycle' || one.family === 'Command'),
  )
  if (errors.length > 0) throw new Error(errors.join('\n'))
  const audited = Schema.decodeUnknownSync(
    Schema.Record(identity, Schema.Array(identity).check(Schema.isMinLength(1))),
  )(JSON.parse(await original(repository, 'command-parents.json')))
  const families = new Map(entries.map((entry) => [entry.id, entry.family]))
  for (const [command, parents] of Object.entries(audited)) {
    if (families.get(command) !== 'Command') throw new Error(command + ' missing audited edit')
    for (const id of parents) {
      const family = families.get(id)
      if (family !== 'Benchmark' && family !== 'Additional') throw new Error(command + ' missing audited feature ' + id)
    }
  }
  const operations = new Set<string>()
  return stays.map((entry) => {
    if (operations.has(entry.operation)) throw new Error(entry.id + ' duplicate operation ' + entry.operation)
    operations.add(entry.operation)
    for (const line of entry.lines)
      if ((lines[line - 1]?.trim() ?? '') === '') throw new Error(entry.id + ' bad plan reference ' + String(line))
    const required = surface.literals.filter((name) => {
      if (name === 'undo' || name === 'redo') return entry.route !== 'fetch' || entry.family === 'Route'
      if (name === 'native') return !['Reliability', 'Route'].includes(entry.family)
      return true
    })
    return {
      ...entry,
      parents: [...new Set([...entry.parents, ...(audited[entry.id] ?? [])])],
      required,
      invariants: policies[entry.route],
      user: 'Perform the acceptance scenario through the editor or host. Inspect changes, warnings and undo availability before leaving the artifact.',
      agent:
        'Discover ' +
        entry.operation +
        ', inspect the target, invoke with the same role via installed SDK, HTTP and MCP, then compare effects and refusal results.',
      security:
        'Authorize tenant, resource, role and dependencies before reading or writing. Deny cross-tenant access without disclosure or side effects.',
      failures:
        'Exercise missing, malformed, empty, boundary, unauthorized, stale and conflicting inputs. Observe typed refusals, retained state and no duplicate effects.',
      persistence:
        'Reopen at the acknowledged revision and verify identity, values, history and session separation. Import and export independently, report compatibility losses.',
      performance:
        'Run the applicable load, latency, memory and recovery checks at plan lines 526 through 533. Retain the measured results and enforce the existing budgets.',
    }
  })
}
