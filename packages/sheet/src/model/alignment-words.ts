import type { Alignment } from './style.ts'

export const acrossKinds = [
    'general',
    'left',
    'centre',
    'right',
    'fill',
    'justify',
    'centreAcross',
    'distributed',
  ] as const,
  downKinds = ['top', 'middle', 'bottom', 'justify', 'distributed'] as const
export const acrossInFile = {
    general: 'general',
    left: 'left',
    centre: 'center',
    right: 'right',
    fill: 'fill',
    justify: 'justify',
    centreAcross: 'centerContinuous',
    distributed: 'distributed',
  } as const,
  downInFile = {
    top: 'top',
    middle: 'center',
    bottom: 'bottom',
    justify: 'justify',
    distributed: 'distributed',
  } as const
export const acrossSaid = (inFile: Alignment['across']): (typeof acrossKinds)[number] =>
    acrossKinds.find((k) => acrossInFile[k] === inFile) ?? 'general',
  downSaid = (inFile: Alignment['down']): (typeof downKinds)[number] =>
    downKinds.find((k) => downInFile[k] === inFile) ?? 'bottom'
