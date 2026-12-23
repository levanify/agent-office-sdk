import type { ReactNode } from 'react'
import { Menu, Press, Question, type MenuItem } from '@office/draw/editor'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

export function ArtifactDownloads({
  id,
  original,
  kind,
}: {
  readonly id: string
  readonly original: boolean
  readonly kind: 'records' | 'pdf'
}): ReactNode {
  const { calls, finished } = useConnection(),
    work = useWork()
  const save = (format: 'records' | 'original') => () =>
    work.run(async () => {
      await finished(id)
      const { url } = await calls.act('download', { id, format })
      if (url === undefined) throw Error('Missing download address')
      startDownload(url)
    })
  const items: MenuItem[] = []
  if (kind === 'records') items.push({ says: 'Contact file (.records)', icon: 'table', onPress: save('records') })
  if (original) items.push({ says: 'The file as it was uploaded', onPress: save('original') })
  if (items.length === 0) return null
  return (
    <>
      <Menu says="Download" icon="download" items={items} off={work.busy} />
      {work.failure === undefined ? null : (
        <Question
          title="This could not be downloaded"
          onLeave={work.clear}
          buttons={<Press says="Close" look="main" onPress={work.clear} />}
        >
          <Wrong failure={work.failure} />
        </Question>
      )}
    </>
  )
}
