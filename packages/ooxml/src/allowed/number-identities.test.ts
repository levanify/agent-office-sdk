import { expect, it } from 'vitest'
import { readXml } from '../xml/read.ts'
import { writeXml } from '../xml/write.ts'
import { AllowedNames } from './allowed-names.ts'
import { diagramDecisions } from './drawing-names.ts'

it('P11 keeps the plain numbers that chevron1.glo of PowerPoint uses as diagram identities, and no other words [cap:SL-26]', () => {
  const names = new AllowedNames([diagramDecisions]),
    space = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
  const left = (points: string): string => {
    const clean = names.clean(readXml(`<dgm:dataModel ${space}>${points}</dgm:dataModel>`))
    return clean === undefined ? '' : writeXml(clean, false)
  }
  const office =
    '<dgm:ptLst><dgm:pt modelId="0" type="doc"/><dgm:pt modelId="1" type="node"/></dgm:ptLst>' +
    '<dgm:cxnLst><dgm:cxn modelId="3" type="parOf" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst>'
  expect(left(office)).toContain(office)
  expect(left('<dgm:ptLst><dgm:pt modelId="Secret plan" type="node"/></dgm:ptLst>')).not.toContain('Secret')
})
