import { Effect } from 'effect'
import type { ReactNode } from 'react'
import { Menu, Press, Question } from '@office/draw/editor'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

export function ArtifactDownloads({ id, original }: { readonly id: string; readonly original: boolean }): ReactNode {
  const { calls, finished } = useConnection(),
    work = useWork()
  const save = (): void =>
    work.run(
      Effect.map(Effect.andThen(finished(id), calls.act('download', { id, format: 'original' })), ({ url }) => {
        if (url === undefined) throw Error('Missing download address')
        startDownload(url)
      }),
    )
  if (!original) return null
  return (
    <>
      <Menu
        says="Download"
        icon="download"
        items={[{ says: 'The file as it was uploaded', onPress: save }]}
        off={work.busy}
      />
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
