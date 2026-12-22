import type { ReactNode } from 'react'
import { Menu, Press, Question, type MenuItem } from '@office/draw/editor'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

export function ContactDownloads({ id, original }: { readonly id: string; readonly original: boolean }): ReactNode {
  const { calls, finished } = useConnection(),
    work = useWork()
  const save = (format: 'records' | 'original') => () =>
    work.run(async () => {
      await finished(id)
      const { url } = await calls.act('download', { id, format })
      if (url === undefined) throw Error('Missing contact download address')
      startDownload(url)
    })
  const items: MenuItem[] = [{ says: 'Contact file (.records)', icon: 'table', onPress: save('records') }]
  if (original) items.push({ says: 'The file as it was uploaded', onPress: save('original') })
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
