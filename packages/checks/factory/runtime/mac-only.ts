import { InvalidRun } from './junit.ts'

export const onlyOnAMac: Readonly<
  Record<string, 'the sandbox of macOS' | 'LibreOffice for Mac' | 'probably a browser that writes AAC sound'>
> = {
  'packages/checks/src/beside-chat/camera-narration.test.ts': 'probably a browser that writes AAC sound',
  'packages/checks/src/beside-chat/deck-movie.test.ts': 'probably a browser that writes AAC sound',
  'packages/checks/src/engines/page-score.test.ts': 'LibreOffice for Mac',
  'packages/checks/src/factory/closed-place.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/fails-first.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/gate.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/nightly.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/reports.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/second-look.test.ts': 'the sandbox of macOS',
  'packages/checks/src/factory/what-counts-as-proof.test.ts': 'the sandbox of macOS',
  'packages/checks/src/search/invented-files.test.ts': 'the sandbox of macOS',
}

export const runnable = (files: readonly string[], place: string | undefined): readonly string[] => {
  if (place === undefined) return files
  if (place !== 'github') throw new InvalidRun(`Choose --on=github, not ${place}`)
  return files.filter((file) => !Object.hasOwn(onlyOnAMac, file))
}
