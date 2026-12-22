import { evolve } from './action-contracts.ts'
import { createHash } from 'node:crypto'
import { readFile, readdir } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import { commands, drift } from './commands.ts'
import { surface } from './assess.ts'

export const fingerprint = (value: string): string => createHash('sha256').update(value).digest('hex')
const locked = new Map(
  Object.entries({
    'page-xls-wording-revisions.json': '1cc4eef934d0c3d744c7a19eeab5ac8568fe697e3242a18c29361e686b608375',
    'page-xls-edit-revisions.json': '02ecc0413d0b199ffc0e1e7ef4b69f291b184e4426c8d9aa9231213a964490e8',
    'page-xls-action-revisions.json': 'b485bd1c178f35c660413793e3b39bf4fcbeb9c5c0bd6886017639d78930e40a',
    'audio-equations-wording-revisions.json': 'c535fe663dd6d4cc8c762c4767052687c3cdfe47873ea0e72666f2bd688ed007',
    'audio-equations-edit-revisions.json': '15553a369b5dedff24cd3cbb5d76f282e78d8539024f0c27061b5f323e0d66d2',
    'audio-equations-action-revisions.json': '3647109cf8b61a95d7d1b96867bab2d6cb0fe65b29ed9a7b0dc3b3f837ecf635',
    'pdf-workflows-wording-revisions.json': 'e5953fcdc8ec516ed7c37dd564165fc488e95b1ca8b90e54ec1d8c43d1213614',
    'pdf-workflows-edit-revisions.json': 'c67c61388f25a579d7db13f6dbc0935c8f08a1a921eb116a7e52f762f5c00c42',
    'pdf-workflows-action-revisions.json': '32197f8df2cc1d405b977ee1c445c978172903c1d9fa59448391922924112f91',
    'linked-views-edit-revisions.json': '7bf5c70bedab13bd07eb5ebc5ce8bbc820110e02f9b6406f0486e575411cc6b3',
    'linked-views-action-revisions.json': '71f9673b0a8c3c9813ec127596ee5faf67ebc99e89115b1563603905dc47edbf',
    'page-fit-wording-revisions.json': 'ae09f9eb114b2294ff0fb4e7aa7e034b27151c75980d4f9d54429e93d7c43276',
    'page-fit-edit-revisions.json': '18a1737ea0969f5ab43aa727b261da3cc64629d6c2f824e29c2fd0b8ded0b32e',
    'page-fit-action-revisions.json': '72d21ca739f1e55e8467adfa02a5fb3418661d9a8f95aeac3a1c32f7f0257047',
    'morph-pair-edit-revisions.json': '7063e012e0f23d9735c92d6aa7e31e9068755a882a3e28969bb8de46dc7932e2',
    'morph-pair-action-revisions.json': 'c5853ce24d7ef177bd0c462ef2c5371b6a8257effbd00d70b92dc59ea24ea67e',
    'cell-steps-action-revisions.json': '115f67b21d9ac50a12ac6b9fab7479eef932a5681a55659a4a5c793569908c7b',
    'slide-reading-edit-revisions.json': '64a3f2d7fa12e1f2df003e30065f3655435fa5019b8291bb8b6cd87e0f839465',
    'slide-reading-action-revisions.json': '29d027b7163dce9afb7191de5ed2934eed619103c7bebe5a15ae27ba4c69b5cf',
    'word-diagrams-wording-revisions.json': '36d227836ac10a1aa13a7aefddbc6d8256a256b67951e67a5c741b41d883239e',
    'word-diagrams-action-revisions.json': '990a01d8f11e7a1f425e4ea58910f51592283ee62e2d9c8b4e70f81ad1b91a03',
    'page-navigation-action-revisions.json': '9b14f3854e70a6e61a5d3fd3bcc78df0c55f8ea7953b140d585c9b9492d09471',
    'text-stories-wording-revisions.json': 'f8ef8a531586d36b88e4c889e14abcd5bd8ce4ce366fa1f2c37d2e3e76cd4d2d',
    'text-stories-edit-revisions.json': '98909ba0ae15ba9cf8b589c3b39ef3f76101b42ad3081469651553cfb006679a',
    'text-stories-action-revisions.json': '7c8acf5d2685ea48c57c774da5cbc14a7c55d7a299c915a4818f948532467c5f',
    'drawing-format-edit-revisions.json': '4d8102147fa92b8c53ca69b650fdc9f7b32326ab7d6332862be914b551598ff7',
    'drawing-format-action-revisions.json': '69447231ce9d642a8e9d42e80d4cb8281710e1274ac2d1c9a59f6448b6e2756d',
    'catalog-copy-wording-revisions.json': 'c85f5b3e4f9bd83a30221de402644b186b1592b03b5842c7ec04954bcf9eca27',
    'layers-paragraphs-action-revisions.json': 'ac240522e4794867b5eafa165d0978e76863d62573ef536e87e35ece5f474ce3',
    'board-schedule-action-revisions.json': '847867e7aa00800f3a57169b1f3957995e5b92fe81b9122fd8c2c0d4371ad919',
    'spill-wrap-edit-revisions.json': 'd051ffbdf5428fa6d79f26a4768599d5cf7370f6a702833cbc6451cb87f39772',
    'spill-wrap-action-revisions.json': 'b8d7032b65cf9d0bb87f6197ee7b540c2f67f1906f82f08b27ec925ebc771321',
    'object-places-action-revisions.json': '99da9b8916089983346bbb8f00d31170c948f0db88e8caf6a4c1c7c0d05b8c8d',
    'delimited-wording-revisions.json': '22712ff880fa1664578df20bc9bc425754bc41287f7117a71f7515f396974f27',
    'delimited-action-revisions.json': 'ce6dd7efca52c0aa274c8fc1f55bf7d8c200cacd98f7fdfd539090c9e7704a50',
    'numbers-links-action-revisions.json': '99aa42aa6e8321a2a78549a249bfe4a0d12de796f1b8a639cc5a41a5c437f1d8',
    'grids-edit-revisions.json': 'fc3e73b2bedbc64d349b963ba67d09ecde5220593d7aad138f70a5ca625e06cf',
    'grids-action-revisions.json': 'efed20cdac3966a30c72ca63c3bff466f8316425765d65b06aa695639a9119ae',
    'quartiles-edit-revisions.json': '7f5eb4f9702ebb28263e4337cb3811b3332fbb5bb7e2d78b0a65c837b8d32e6a',
    'model-views-action-revisions.json': 'c1915594d962230f825d2192738cc11d0db66e884156badc02522b37cc46a4fd',
    'sections-action-revisions.json': '1d533e43d49ac1586c4fae9124f8628738f3fdc6b2ef4d5c2a1b4df39a1bed1f',
    'kanban-edit-revisions.json': 'd1eafd1e07d66b4e693e17fac10f0419b3ab53992a6070ecc2f185fb0594f2ae',
    'kanban-action-revisions.json': 'd0c651b10ca989a33f5b8723ae38a5f5434b5253da09e2cafe0e06ffb4435ac4',
    'designs-wording-revisions.json': 'abe0d65f423fcc2bd9a35c4ea6346a22483452da8ff4bf88e991515ca3d99b9f',
    'designs-edit-revisions.json': 'e626a433e6002bc2deabe8526aa3816fad51c67a1a413a5772c90fa143accb59',
    'designs-action-revisions.json': '4a699380d95ee62dd4ad0b0d58489a7fe666cd5cf28fd52c10d4b8ce6eab732d',
    'barcode-action-revisions.json': '8400721abdccb9a1af113d28c0ead56b98652d7397eae0574f674bd753ce653b',
    'details-edit-revisions.json': '6377fa9d553397a0f4fdca77c8b40a1185b827a2c3bde5021c35c4896a40300f',
    'details-action-revisions.json': '3e13e1ccc2a39600fc5e71ed50d6015dd82cb579cc6b0b12c7712be87da58b21',
    'slide-page-wording-revisions.json': '547cea3b11b1630654f5fda6b082d13431ed7d7d36d1d21ead9e4033dbc63844',
    'slide-page-edit-revisions.json': 'c58f983840b485c15f6d8c31e38336eb52f08f7bb21ec09e113e33c88d1596a4',
    'slide-page-action-revisions.json': 'f0a26a1b8ccf5bc911be271346ac32a54b42404b014fb9441011af7d3c57f93b',
    'board-stacking-action-revisions.json': '727b4188d45d78bcf2b78d6a31015d553a92d9a1c120a4a8009f1e8bcb38703a',
    'grouped-records-action-revisions.json': 'ae337026d372c366c68787ac55b72c3c8f69d000a8f05c3a1e4ce32469991765',
    'image-rotation-wording-revisions.json': '0d532e541cf855394e0a668bd3796f8d582c7bd02540f895a7273c8f86d2e5ce',
    'image-rotation-action-revisions.json': 'd88fda8a384b748a890723b883e297daf011a5fdf6b828b4cebb88a651245f7d',
    'folds-wording-revisions.json': '5b33a0c3759e2b63bd6c08956a55b8d8870d4775a6da419141b451295619751e',
    'folds-action-revisions.json': '88bc03afe50a2f92d6e7d7aaad36f8e5c9aa1d12ae153a1605c91f4d87f47c9a',
    'picture-filters-wording-revisions.json': 'aaa4dbd000a6b8ab010aef89724c87a5e030282d36f5732decd90543ae4e8666',
    'picture-filters-edit-revisions.json': 'cdfdfa1bd29583c1d6d1c7ae9cb013f7b5d3cb06437bd668c8cbbaeed48be345',
    'picture-filters-action-revisions.json': '5209d7236f6411bac69b7d98ac70f61bbd5faf24026b0c50466bc0fc520d6768',
    'range-inspection-action-revisions.json': '3491e9dc89fe949a3c43ef98ce3b1c04e0cd5b415dc77252bc0e505f37a01738',
    'governed-grid-edit-revisions.json': '950194a177d5ff59b512258d4a898db906b1c1feb37ef69ebb49c55dab0ea0ad',
    'governed-grid-action-revisions.json': '321d98512766c97b8601069be3d8fb248951029e10030729ebf15a16093d662b',
    'navigation-wording-revisions.json': '0e2b5b53bd6867a0f72a1e9bd7a14c72e35c69edf06c57e72badfc4cd6109c8b',
    'navigation-edit-revisions.json': '7e60bd44409037ea0a541d48796012ccf714dc8eb1b378ec2236d1dc103d34ff',
    'navigation-action-revisions.json': '7e542721c9c0d3c7beb1dd947e182ef4a96640a99e7630c67f32edbac808f051',
    'scalar-refresh-edit-revisions.json': '7514262e058a1147f36982996f4ddec96519236d6797a947d2737455c205bdb4',
    'scalar-refresh-action-revisions.json': '10e16e4cacc9f474069cf2dd43fc05910811b90db0457a810a93a06da44453b6',
    'joint-inspection-wording-revisions.json': '8b090ac719c55821d820c2841175495a392a1abd0e31f11bb082b84dd328f2ab',
    'joint-inspection-edit-revisions.json': '917e033afd156540666e3267f5e4615513a50f77c70186095fea0b6cbed908bd',
    'joint-inspection-action-revisions.json': '07144fae8ea46ee09cecc79042e47f5ecde0fee48482f1dc069b8df0a10ac9d4',
    'pdf-reader-revisions.json': '5d5d3b1743753d42bf18288f279e76d1e33d43425d52424da0a40b72df1e8997',
    'board-place-revisions.json': 'fad425d013f5e1c75604015d6151e02b93c3d38ac4d168579c6154b3c46dc51e',
    'checklist-revisions.json': '07fc20a6629410f269b4d80437a9aa67e6b1bdc760646ca70b7fe804d4d88ed4',
    'series-order-revisions.json': '41f25fe171c18ceab477da27dc4f13b8dc62640049784c87d855444fe03e3a2a',
    'edit-revisions.json': 'e5941c30ac3748e715730a4d856fc006aec1ee8d385aa8b4f67c1166c8f71f1d',
    'contact-revisions.json': '015b74b092fe1f7d4cbddd8da89949c8792a6f10e4f033316fbb3a551d104318',
    'records-revisions.json': 'fa158e12ef2b32b177990cc6e1b18ee3f16b319035c2ff30764a6c2f87927d11',
    'action-revisions.json': '156e3d5f2ef6b4a02cd4bdf5a5fee328161a84ecf17a195574854aa25b4dcedd',
    'v1-baseline.json': '32ae486f4720d45972e54d097be17d125d982692abcbe7c5aa56ae3d3ebd943e',
    'speed-inventory.json': '53325898067dc5ee53aef2e1277450c33bfb8491adda9557223cb24c46ccba9a',
    'test-inventory.json': '168485e7bc79fed678a2addaf802696252ea66cbf1f93ab1c624fe5447ca95a8',
    'command-parents.json': 'e18548554a4cccf12fa78bc2601b5248ff640bf4b10b94bc3daa112794bd11c5',
    'native-history.json': '92547cd7f7393e328a6f4b3dfd4b620018ad1184e06eee65fd88e3e0decd7589',
    'first-failures.json': '0cb1d1a158a9344d8a0681b44dbfab24635584def80bbad1a715db658ef8287d',
    'case-history.json': '82c852d3538b61c32a52765fd1bb80b72012fd3c181acea4145ef205d96365f6',
    'source-baseline.json': '88b1965b7d863629133ad922824570a9f42ab3bd68d86550ddda7c9a2638e9fc',
    'specifications.json': 'ec7ff1296d69f1d64b5bf6b805d089df8ed87a8adb5618422f45bfedb8868b99',
    'baseline.csv': '8ffe856c82a1163ed8a11946d77363cfac824c32b3b042b97ea8cea65b54dec5',
    'original-functions.txt': 'bbf4e8e36c4f45c0de8c93cac387b42dc5648f1ee757f9373b89f479a315de25',
    'expanded-plan.md': 'd0a9ac02cf41e50a3a0bccfe2e54ee713169bb9f06c96cfe000bca4a13a7ba6a',
    'progress.csv': '25e2da972bb32f5ef8348f7d3c59e9f07bf611b80f0e9333094288f9d4a3e79b',
    'charts.csv': '1d46bc036ecf700b1c7c98fea65c3cc102f4aaa25ce27beac993679638d2d9a7',
  }),
)
export async function original(repository: string, name: string): Promise<string> {
  const content = await readFile(join(repository, 'docs/coverage', name), 'utf8')
  if (fingerprint(content) !== locked.get(name))
    throw new Error(
      name + ' differs from the protected scope. Preserve the baseline and record new evidence separately',
    )
  return content
}
const words = z.string().trim().min(1)
const identity = z.string().regex(/^[A-Z][A-Z0-9_-]+$/)
export const specification = z
  .strictObject({
    id: identity,
    parents: z.array(identity),
    family: z.enum([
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
    route: z.enum(['edit', 'fetch', 'job', 'session', 'governed']),
    lines: z.array(z.int().positive()),
  })
  .refine((entry) => {
    if (entry.family !== 'Route') return true
    if (entry.id === 'ROUTE-ALL') return entry.route === 'fetch'
    return entry.id === 'ROUTE-' + entry.route.toUpperCase()
  }, 'Use the policy matching the operation in the route contract')
export const commandPins: ReadonlyMap<string, string> = new Map<string, string>([
  ['CMD-DECK-APPLY-PROOFING', 'fb33acf6d59f33fc5b33ab75d12e99ca27282f28a571fa02ee8dd858dfa0a500'],
  ['CMD-DECK-COPY-FORMAT', '2a8dbb57872dd2e1e37fdb0c4b20d05dfda801757ceb94a7b0170786bd455ab3'],
  ['CMD-DECK-MOVE-PARAGRAPHS', 'eff6431577e74dd771ff909946e18e114da6da5ac8b61fc0dea97cccc14ce13c'],
  ['CMD-DECK-SET-BUILDS', 'c4e1f7ce40f95f8fa32772d53e091bb0dd0f92a930e113060e04eb12e447b2dc'],
  ['CMD-DECK-SET-DESIGN-LAYOUT', 'a881dbbc0b1bcb991a6a20430ae484973e251f264a5e5e76741b488cfd3f64b5'],
  ['CMD-DECK-SET-DIAGRAM', '4ba6257d06a9b99ad5ef9f397331b6cfda225930d6eb0e6103db0fe2a5cdcd37'],
  ['CMD-DECK-SET-MEDIA', 'c9ebb688204ed3921da03f85c5f4676bcfaac3099e31ff48d088ca6eb3e9528b'],
  ['CMD-DECK-SET-MODEL-VIEW', 'cb017190607dfeb367a4a926a6f5e3b2867bc7af893e4f328b5b29069b14d800'],
  ['CMD-DECK-SET-NAVIGATION', '71dd9600591a74e3b81c3c1c7d6b0a3082e017d367c8b5f53e448a17c478d810'],
  ['CMD-DECK-SET-SECTION', '0d9b8d4d4de081a2a523cade03f401c2a78c9b9ab4b23003e433a41d821ad100'],
  ['CMD-DECK-SET-SHAPE-PATH', 'ac04044f258a205fe894a0e397659ef6eaa21209462d01c803dffb7d7b5b7fed'],
  ['CMD-DECK-SET-SLIDE-NUMBERS', '8241582a4b46d0865ca401f90dcc0f477926e9baf9a7bbb25eacd1957175ce9d'],
  ['CMD-DECK-SET-SLIDE-SIZE', '23c856e9bc6d4526c0762e2a7128183db8df927ecc49eb028d58d59d0d30456b'],
  ['CMD-DECK-SET-THEME', 'f05ef735d707422419c5d020ff344dc9bdc94afff4441c580b56c47248c43823'],
  ['CMD-DOCUMENT-DIAGRAM', '382ed5a380fd80f6a1fba412bc1d76110d67f29c88e0809d87da656e9af0b53b'],
  ['CMD-DOCUMENT-DRAWING', '53267e81dfa0ef02ab2d1f99cc0699b2ebaed67758324721f37827ca1679da96'],
  ['CMD-DOCUMENT-EQUATION', '5a6c07bdcdb816661f04303346b7b0ed86e723cf71eccab13d9642b9da974ddd'],
  ['CMD-PDF-DELETE-PAGES', 'e4ab63dbeb17fa007cd2a49b6d23862a946cdfca946c4693c98d75bf02de3d9b'],
  ['CMD-PDF-EDIT-TEXT', '6ff7546d7a96f713d9ba2046d78deea725c5d3e1a45627a63d5cb4455099cd88'],
  ['CMD-PDF-IMAGE-CROP', 'edd871cf8ad90b6125d371a048967e31d1a7d60bd2c90028c3c785b3a353e7c1'],
  ['CMD-PDF-IMAGE-ORDER', '387c304da7723adaf76d07d97961a1dbc3820bbea9ce4d10f957df5d49fc63d4'],
  ['CMD-PDF-IMAGE-ROTATION', '2ded10f492ed10fd31b97d4eea4bda610a10972f39975699e4a66a6ee1111e32'],
  ['CMD-PDF-INSERT-IMAGE', '9047de7fa49cfde8fb0838a36888203fe463091005897e621409176f7a4f793b'],
  ['CMD-PDF-INSERT-PAGE', 'dfa586cf46f497200760f777d4a86e3a21766dc1dbe6a7eb8ab145774eb53d57'],
  ['CMD-PDF-MOVE-PAGES', 'da37e216272f0c251f8fd33a819da2cfb85f57fc929876481c17eb1e239a5661'],
  ['CMD-PDF-PAGE-BOXES', 'a0d890234f0b1e9b5b93befd11bc7b3bc059a929b355cdcacdab140644f796ca'],
  ['CMD-PDF-PAGE-FURNITURE', 'bcbfc58a283c8c6445bdee4bbf7a45acaa4eb25611d76fa3c98b084aa15c0c20'],
  ['CMD-PDF-REPLACE-TEXT', '0cb319ba9d7d9e2c27fa64eed897e5bb88736f7f3ec96b167596c47f4df27212'],
  ['CMD-PDF-ROTATE-PAGES', '9a52a9dfd67c0d3ed9c522639777b319689c42ddfdb8b6835cb34f041ff881ef'],
  ['CMD-PDF-SET-IMAGE-BOUNDS', 'd32a7257fc3efe3d5deb9afde8ee22c2bcb47457c7a22c0955895514c3e50e86'],
  ['CMD-PDF-SET-LAYER', '38c5a58571f6e5ebf332d76b517cdd108665dda3f2cd466c300e3ceec3772f94'],
  ['CMD-PDF-SET-PDF-LINK', '301a85c4e534ea739b8cdca87f005141ad5858c9513866532b4a8d61af20facb'],
  ['CMD-PDF-SET-TEXT-BOUNDS', '4a1f38136772e20db9e70091cbff265c4b3c6a3d880d853dbf4d8894377e5e77'],
  ['CMD-PDF-SET-TEXT-BOX', '655cb891d33c691dfea030f850e195ff5e81d536bb640383a5458bdc30c7bc06'],
  ['CMD-PDF-SET-TEXT-STYLE', '9d5c84bae92f55558ec0c7dcafbb7f82a246e6bd209ae2d52e4712ff0387f67e'],
  ['CMD-RECORDS-FREEZE-BASELINE', 'd2b901c1a53b7ed9434b76ac87ae63156e576da02f916f1b1f59425f3a51dee0'],
  ['CMD-RECORDS-SET-DEPENDENCIES', '527af7aa12e0e6c06800b225762ee9cd7cbf1c9ed15981149bdc9e0f174ec130'],
  ['CMD-SPREADSHEET-MOVE-CHART-TO-SHEET', '6acff5c144073194dd5bb4b6119319fe964909a2a12b5c715abfee0f0d0ce5be'],
  ['CMD-SPREADSHEET-RANGE-POLICY', '589a80b0ec4afeae53c9f455ad6ac5140a394f7d077f4bd06a80ae389b2e9aa5'],
  ['CMD-SPREADSHEET-RECORD-OPERATIONS', 'a4f740f825b27b773a9e97626c6dd38d500e7901476301b4af888c062cc3e704'],
  ['CMD-SPREADSHEET-SET-CELL-WATCH', 'da703d9125a0238c3d46cb76f801aa9a02f6042dd14acaf7f8b4e4d66c314a3f'],
])

async function additions(repository: string, initial: readonly z.infer<typeof specification>[]) {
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
    const entry = specification.parse(JSON.parse(text))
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
    starting = z
      .array(specification)
      .nonempty()
      .parse(JSON.parse(raw ?? ''))
  const entries = evolve(
    [...starting, ...(await additions(repository, starting))],
    [
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'records-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'contact-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'checklist-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'board-place-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'pdf-reader-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'joint-inspection-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'scalar-refresh-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'navigation-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'governed-grid-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'range-inspection-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'picture-filters-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'folds-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'image-rotation-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'grouped-records-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'board-stacking-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'slide-page-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'details-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'barcode-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'designs-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'kanban-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'sections-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'model-views-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'grids-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'numbers-links-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'object-places-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'spill-wrap-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'board-schedule-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'delimited-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'layers-paragraphs-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'drawing-format-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'text-stories-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-navigation-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'word-diagrams-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'slide-reading-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'cell-steps-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'morph-pair-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-fit-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'linked-views-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'pdf-workflows-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'audio-equations-action-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-xls-action-revisions.json'))),
    ],
    [
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'series-order-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'joint-inspection-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'scalar-refresh-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'navigation-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'governed-grid-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'picture-filters-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'slide-page-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'details-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'designs-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'kanban-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'quartiles-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'grids-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'spill-wrap-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'drawing-format-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'text-stories-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'slide-reading-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'morph-pair-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-fit-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'linked-views-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'pdf-workflows-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'audio-equations-edit-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-xls-edit-revisions.json'))),
    ],
    [
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'joint-inspection-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'navigation-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'picture-filters-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'folds-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'image-rotation-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'slide-page-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'designs-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'delimited-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'catalog-copy-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'text-stories-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'word-diagrams-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-fit-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'pdf-workflows-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'audio-equations-wording-revisions.json'))),
      ...z.array(z.unknown()).parse(JSON.parse(await original(repository, 'page-xls-wording-revisions.json'))),
    ],
  )
  const errors = drift(
    commands(),
    entries.filter((one) => one.family === 'Lifecycle' || one.family === 'Command'),
  )
  if (errors.length > 0) throw new Error(errors.join('\n'))
  const audited = z
    .record(identity, z.array(identity).nonempty())
    .parse(JSON.parse(await original(repository, 'command-parents.json')))
  const families = new Map(entries.map((entry) => [entry.id, entry.family]))
  for (const [command, parents] of Object.entries(audited)) {
    if (families.get(command) !== 'Command') throw new Error(command + ' missing audited edit')
    for (const id of parents) {
      const family = families.get(id)
      if (family !== 'Benchmark' && family !== 'Additional') throw new Error(command + ' missing audited feature ' + id)
    }
  }
  const operations = new Set<string>()
  return entries.map((entry) => {
    if (operations.has(entry.operation)) throw new Error(entry.id + ' duplicate operation ' + entry.operation)
    operations.add(entry.operation)
    for (const line of entry.lines)
      if ((lines[line - 1]?.trim() ?? '') === '') throw new Error(entry.id + ' bad plan reference ' + String(line))
    const required = surface.options.filter((name) => {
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
