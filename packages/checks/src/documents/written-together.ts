import { idIn, type Caller } from '../server/test-office.ts'

export const writtenTogether = async (who: Caller, into: string): Promise<string> => {
  const id = idIn(await who.do('create', { type: 'document', title: 'Together', in: into }))
  await who.edit(id, [
    {
      edit: 'insertBlocks',
      where: 'end',
      blocks: ['Alpha', 'Bravo charlie', 'Delta'].map((paragraph) => ({ paragraph })),
    },
  ])
  return id
}
