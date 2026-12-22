interface ReviewedRun {
  readonly id: string
  readonly file: string
  readonly prior: string
  readonly current: string
  readonly amended?: string
  readonly first: string
  readonly repeat?: string
  readonly correction?: string
  readonly added?: string
  readonly setup?: string
  readonly reports: readonly string[]
}
export const reviewedRuns: readonly ReviewedRun[] = [
  {
    id: 'SL-60',
    file: 'packages/checks/src/decks/inactive-controls.test.ts',
    prior: '3221813cb4c779fbefe9e60b75cfb1fe94c5b53e3182f099b10fe51a77d57ce9',
    current: 'c9d3d3c4e28a7dc9decc37c137b4bb2b89500ec1514147168a953141d428aba9',
    first: 'c6608a4b9db012ef4d8dec9bbe39f375e97f5646',
    repeat: 'f00ad1b42170e90b660eb5b8f7af92eb7934d66d',
    reports: [
      '538578b43231d58cddd72c2c3f7e6957898c7fac0cd0520b1561a49d9eb8351c',
      '163d33e393134b5eb4a3554fe83ee75daa8bb244865fcc674216165262c7fd2a',
    ],
  },
  {
    id: 'WORK-G1',
    file: 'packages/checks/src/factory/download-wording.test.ts',
    prior: '90b6b5027b679e9236968061afbc152480881e1cd72d27e35cffe444b6441ba9',
    current: 'd26534879d54deca7c2164fba89f8f59e67bf359caff89718a745cbaa4261cf3',
    first: '409a47983c37a6c4d87bf9664d8e600bd5efaac9',
    repeat: '80033aa9391c21aaf29fd3cec65050259481b2d2',
    reports: [
      '4ef3fece590daff2219c636fc2d8286a3487e199d902054702835e18e5d20319',
      'a0740ed9cf2452b6cad319b89b949e46b73cad340cb431955b8e084c8f321f2d',
    ],
  },
  {
    id: 'SH-01',
    file: 'packages/checks/src/engines/copied-pivots.test.ts',
    prior: 'e696eae29e4aae40fa1ac367c9c483d10c4f02cd5abb6d3ebbdea433576e224c',
    current: '4d6d242951cf56e78fd703bbdc946baec16698089227599aa8fd7928b204b60d',
    first: '06b74bdf40739d9f46aa2b0f3bafeb164d176413',
    reports: [
      '1ddc0a286c0c10f0885c21c2185b7ec9a9146dc37050978e1aa18a61820fe610',
      '0fe691903b6bc42d945dc16a742e49e174077ea9751cc5b12c61f21cdddf5888',
    ],
  },
  {
    id: 'SH-67',
    file: 'packages/checks/src/beside-chat/private-recovery.test.ts',
    prior: '01619aa79753c41930cc3b86039f76dfd26151160a6350fb8f878f87f08c9dd7',
    current: 'e7b7949e6a1edf2ff97a5f2f0d4ca515173ddfb7115fbed85923912577480568',
    first: '3f9435138a9729a52f6ccade6fd8fc87547f58ba',
    reports: ['04c99a1e8bb9540c7b5b5a17eac436189449bb258a6e5ccac69f3ad6959d359c'],
  },
  {
    id: 'DO-63',
    file: 'packages/checks/src/beside-chat/private-recovery.test.ts',
    prior: '01619aa79753c41930cc3b86039f76dfd26151160a6350fb8f878f87f08c9dd7',
    current: 'e7b7949e6a1edf2ff97a5f2f0d4ca515173ddfb7115fbed85923912577480568',
    first: '3f9435138a9729a52f6ccade6fd8fc87547f58ba',
    reports: ['146e353d32f772004140c4d39df4ddc06ff42e3329e7f0f8dde82ec4093da713'],
  },
  {
    id: 'DO-37',
    file: 'packages/checks/src/beside-chat/picture-wrap.test.ts',
    prior: 'f966db759d23c2d26d54092d5425d070188cca99e9970d9af24136dd92c2426a',
    current: '1cd07b72cc0c2a00e64f16fcf45ccb92b972671b47caa4724f6e499377ec4470',
    first: 'aeb5166f3e5c005250a68632f4e29bb2cebfd039',
    reports: ['2e375b4485540a3f896155aa967586d7f066135c83adeed1a6a9a12e17b46163'],
  },
  {
    id: 'DO-38',
    file: 'packages/checks/src/beside-chat/picture-wrap.test.ts',
    prior: 'f966db759d23c2d26d54092d5425d070188cca99e9970d9af24136dd92c2426a',
    current: '1cd07b72cc0c2a00e64f16fcf45ccb92b972671b47caa4724f6e499377ec4470',
    first: 'aeb5166f3e5c005250a68632f4e29bb2cebfd039',
    reports: ['947f44516b5c4cc36bacf246802de9879c063c93766f5e9806e05377aa47dd0f'],
  },
  {
    id: 'SH-68',
    file: 'packages/checks/src/server/cell-history.test.ts',
    prior: '739ad3ef5321a04ba8fd49c2c052af924b6db602d0fb58f07f65fbcc0f291b44',
    current: '23c71ad9f2d39d5b09f48461057bd4fe29774340af8bd3b4e638dca3ae732b91',
    first: '9d369e4e52b7f9437ff8af10a6a99ec83909de89',
    reports: ['bc6c2be0c306e2fbe2953deab1e39eeca8e76ed86f93790e7db939022629ed1a'],
  },
  {
    id: 'DO-58',
    file: 'packages/checks/src/server/deleted-selection.test.ts',
    prior: '4c7f53643e51901660204ee447548888bea8c878d4c8a85991dc3f787b715c20',
    current: '03ec052ed84fc45e83af4defb3891ed8643a9a36c7d46687144e9d6f13d0544c',
    first: '15f1be68b62a6eeeb533a416530b5f501da8f514',
    reports: ['47cf73f0477e937c0883c49b4bdf7dd490f5021f66210e30d5d65238312877d1'],
  },
  {
    id: 'SH-70',
    amended: 'a4d6dd41343ea2682d7027d38698543824e08fb20ceb65c09dbbf40a6b404ae9',
    file: 'packages/checks/src/beside-chat/protected-focus.test.ts',
    prior: '93ff213c9936c8897565e7c4b5659f48d2d91a4325647abc87d29ea135ee8491',
    current: '766c344fc3697f555eabc4ebdad0b0b6bd9d46fa66e47a8a669f931bf3d4d9f2',
    first: 'c001acf1a513dbf708185533faf42f5bb0b6ab02',
    repeat: '59b30ed4c21e636b06c8b718523e0c81b9e960c8',
    reports: [
      '00d31fa2984b587e92777b1bebcc8d1b098e63adb6ed49fb53308092385a6c18',
      'f135f112f896b18665749caff1d4d685e76c47dd8e90ad1cbce0ba50fc12720a',
      '53babbabb640ae2fe756259a536d0beab2381d751713653b9a0fd7f2158badbd',
      '038cce473aa52fca65fd84236f567118d567b83e6c68afc9bca574c0e7173ce6',
    ],
  },
  {
    id: 'SH-71',
    file: 'packages/sheet/src/changing/principal-gate.test.ts',
    prior: '8cadaa63701e3b477fb4e37dc375bcfedbb89d31490378cdb407a7f43515d44d',
    current: '0ec2045dadf81b4ffd64658e4c33b0f73a35489a11064ba8794c195e6c420068',
    first: '0075ae686a76f6ca34b4704a3e06741a9ea68af1',
    repeat: 'e6363ec32c94fdc2f67b0cab9f6a6d2d8513d143',
    correction: '1772d28aa865245b3835cc4cfa3f48cf6ca83ec4b6d66abdbd41e5661001c9b8',
    reports: [
      '3d852c13694be1db6c27e62ad1dde5b60d9cd5816e6a02e55fbfbae162cd0cc6',
      '24d52808b1d81b784f1e94e0be6ca00a69afd63567da5f835ffc6cda90fb963d',
      '8f22ef6f417d2f2a21b3d15f2ea59252047d2f6f92597b078e8c6fc8cede5a11',
      '39be7f2b711159656add308d5d20f591ad0961408daac95a05dda8f2dbaff973',
      '1772d28aa865245b3835cc4cfa3f48cf6ca83ec4b6d66abdbd41e5661001c9b8',
    ],
  },

  {
    id: 'SH-71',
    file: 'packages/checks/src/server/range-policy-draft.test.ts',
    prior: '672ccb3d662da3cad325ba9129b7aaccbdf045f392b73689d67e8c62dbcda479',
    current: '3db0723fd2099cf738b4ee3d481a3de4a418fe3bf2d8e58e39f544da002417df',
    first: '83b691f8dd47277c249c4312872f784ef203fe5d',
    repeat: 'cf8de6a19a7a6005b13d509f8d6a3d2ac8624611',
    reports: [
      '59b53896a756116c6150a1558c96cc0b8871b76bacc07f1405d63eddfa5db24e',
      'ec578497ad1080ea426933982edeb301232c7afabb55e9bdf3029ffc8a620063',
      'eb2a358d01480b55235ed47b2a5811cc6c6c5bad51834aa921a7c29c6b472cfa',
      '42ded629f8309559f3fdb08b79970bba7b3d0a122c51921cedfc6e1ee1dbcac2',
      '06a8ef13f222ead1b78fac1b3e6162fc18a8d8e960e304b7f844f112c1c9bbf6',
      '6a836fcc649fde051b62bffb7afb77bbe4969650670cd14dcecb71bb11ad89aa',
      '4e6b2944f27bdec45b24dcbdef20ac687975a7debb7119c6ab80b0b4561514f2',
      'b1a442be39e26764435f39d6397ee9344fa27f963acd2e00036f7a202420f8c1',
      'dfb57eb8e19c0f0207d6cd9e228e225d82b8d3de880d7658c1866c505b528573',
    ],
    added: 'dfb57eb8e19c0f0207d6cd9e228e225d82b8d3de880d7658c1866c505b528573',
  },
  {
    id: 'SH-71',
    file: 'packages/checks/src/server/range-policy-calculation.test.ts',
    prior: '0fe94aad2f0d887220e3b20bb95c8523e03e41eeb48db3d2f41a2d828aef21cd',
    current: '459bc9acf7704b7d9bf1fbd6a898ba99889dbac3d07a7939cfb0f6ee126f32aa',
    first: 'bad968060520f35e208fa5962ed578141fa168af',
    repeat: '4a6a09faef4fb398c24a048627ecb89ce0300845',
    reports: [
      '05fbcfad323cf545503b46921e021af6e83a92bd027a84516dac0192db0b5a58',
      '4f1f03d4fb76cda3b05eeb3eaeed019a7f4f4bbde829b8b8dd0cf40cfe1531c5',
    ],
    setup: '05fbcfad323cf545503b46921e021af6e83a92bd027a84516dac0192db0b5a58',
    added: '4f1f03d4fb76cda3b05eeb3eaeed019a7f4f4bbde829b8b8dd0cf40cfe1531c5',
  },
  {
    id: 'CMD-SPREADSHEET-RANGE-POLICY',
    file: 'packages/checks/src/server/range-policy-draft.test.ts',
    prior: '672ccb3d662da3cad325ba9129b7aaccbdf045f392b73689d67e8c62dbcda479',
    current: '3db0723fd2099cf738b4ee3d481a3de4a418fe3bf2d8e58e39f544da002417df',
    first: '83b691f8dd47277c249c4312872f784ef203fe5d',
    repeat: 'cf8de6a19a7a6005b13d509f8d6a3d2ac8624611',
    reports: [
      'ae47c49178f0f52d3cf8cdea3b41c1b72f7f9bb09a16cc24cd99d9c5799224a1',
      'fc157d561be25e00a348545a4bb1c7bd755a714dd966d024d6f0b3896a11b5e1',
      'ef367eb35b91051272731fdbec3c85e4f35fc8e6c14ae652f9012790e5b3f1d4',
      'fe7033df4db83de1fa6c711f5583e814e21aa92056c7c8106985924809b7f131',
      'ffc8a32f9cd277209c993ca8a92910f14f08d4cce7d070f1454f4f85837cd740',
      'f67c01e6f16b8b0a348d89b4477e0d0537b1d0993bfc092d1008a0902a51a53b',
      '36292046acc3b9ad48592312a1365f1d816943002f731dcad4dddecf0eb6a70b',
      '0381d1b4001abab5071f07b3538e4858ef2250ca202be2bd5479969904ba32fb',
      '10543049d48dda2136258828958b663cde992ebff7841fdf9961d914f8e1ef95',
    ],
    added: '10543049d48dda2136258828958b663cde992ebff7841fdf9961d914f8e1ef95',
  },
  {
    id: 'CMD-SPREADSHEET-RANGE-POLICY',
    file: 'packages/checks/src/server/range-policy-calculation.test.ts',
    prior: '0fe94aad2f0d887220e3b20bb95c8523e03e41eeb48db3d2f41a2d828aef21cd',
    current: '459bc9acf7704b7d9bf1fbd6a898ba99889dbac3d07a7939cfb0f6ee126f32aa',
    first: 'bad968060520f35e208fa5962ed578141fa168af',
    repeat: '4a6a09faef4fb398c24a048627ecb89ce0300845',
    reports: [
      'c4244a30dfc4e4c7251bb35e1fc61ad0542402243b85addb6d116e38b0446d90',
      'fde5c446264adcd48c39581ac9bd44eac3581fa72a6a3e0d6fbaf96c4e187132',
    ],
    setup: 'c4244a30dfc4e4c7251bb35e1fc61ad0542402243b85addb6d116e38b0446d90',
    added: 'fde5c446264adcd48c39581ac9bd44eac3581fa72a6a3e0d6fbaf96c4e187132',
  },
  {
    id: 'DO-27',
    file: 'packages/doc/src/layout/letterhead.test.ts',
    prior: 'b7dd2708fb3e4eaa9eaf73ed2e4ee5cf9bfc8dc817c5959b2e752c8833744305',
    current: '4ae679ae072baf95f8235f3942b7c1ebf04292adb733eeb8ab8b3406d19efe68',
    first: '72601bd63d7d327c3c1de62d7832c21153a7a284',
    repeat: '475ef20feba68950fa3956c4d16701c348bae591',
    reports: [
      '8b0538007ace22b415bc28d10655097137777b00151309b82ff5d1fab0f0e8c7',
      '56ee9e9ff1b65c7cf1522656d16d92c704d009bc2b15fafa39343e1fdb5d0266',
    ],
  },
  {
    id: 'CMD-DOCUMENT-SET-HEADER-FOOTER',
    file: 'packages/doc/src/layout/letterhead.test.ts',
    prior: 'b7dd2708fb3e4eaa9eaf73ed2e4ee5cf9bfc8dc817c5959b2e752c8833744305',
    current: '4ae679ae072baf95f8235f3942b7c1ebf04292adb733eeb8ab8b3406d19efe68',
    first: '72601bd63d7d327c3c1de62d7832c21153a7a284',
    repeat: '475ef20feba68950fa3956c4d16701c348bae591',
    reports: [
      '54ab2b9fe1f15eb347d13bfe07d70ac31bcc2d74e85fbbfe34d8ce906df0c26b',
      '74103d288aa6f1788cf3c2a53fc6338a98800a479fc4eebb8669cded60e5646f',
    ],
  },
]
