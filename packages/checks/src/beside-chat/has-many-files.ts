import { idIn } from '../server/test-office.ts'
import type { Site } from './site.ts'

export async function hasManyFiles(site: Site): Promise<void> {
  const { acme, acme: { boss } } = site
  const folder = idIn(await boss.do('create', { type: 'folder', title: 'Folder 000', in: acme.shared })), file = idIn(await boss.do('create', { type: 'spreadsheet', title: 'File 00000', in: folder }))
  await site.database.ask(`insert into folder (organisation_id, workspace_id, id, parent_id, name) select organisation_id, workspace_id, 'f_many' || n, parent_id, 'Folder ' || lpad(n::text, 3, '0') from folder, generate_series(1, 99) n where id = $1`, [folder])
  await site.database.ask(`insert into artifact (organisation_id, workspace_id, id, type, folder_id, title, made_by) select organisation_id, workspace_id, 'a_many' || n, type, 'f_many' || (n % 99 + 1), 'File ' || lpad(n::text, 5, '0'), made_by from artifact, generate_series(1, 49999) n where id = $1`, [file])
  await site.database.ask('analyze')
}
