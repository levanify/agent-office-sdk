import type { ComponentType } from 'react'
import { Press, Question } from '@office/draw/editor'
import { report } from '../connection/failure.ts'
import { DidNotArrive, type Load } from '../workspace/old-page.tsx'

export const laterQuestion = async <Props extends { readonly onLeave: () => void }>(
  load: Load<Props>,
): Promise<{ readonly default: ComponentType<Props> }> => ({
  default: await load().catch((error: unknown) =>
    report(error, () => (given: Props) => (
      <DidNotArrive
        load={load}
        given={given}
        around={(says) => (
          <Question
            title="This did not arrive"
            onLeave={given.onLeave}
            buttons={<Press says="Cancel" look="plain" onPress={given.onLeave} />}
          >
            {says}
          </Question>
        )}
      />
    )),
  ),
})
