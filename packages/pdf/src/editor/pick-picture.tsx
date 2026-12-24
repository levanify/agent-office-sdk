import { ChooseFiles } from '@office/draw/editor'
import type { ReactNode } from 'react'

const pictureFiles = 'image/png,image/jpeg'
export function PickPicture({
  says,
  shown,
  picked,
}: {
  readonly says: string
  readonly shown: string
  readonly picked: (file: File) => void
}): ReactNode {
  return (
    <ChooseFiles
      says={says}
      shown={shown}
      accept={pictureFiles}
      onFiles={([file]) => {
        if (file !== undefined) picked(file)
      }}
    />
  )
}
