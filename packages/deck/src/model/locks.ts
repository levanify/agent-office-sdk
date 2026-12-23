import { elementsOf, flagAt, type Element } from '@office/ooxml'

const lockNames: readonly string[] = ['a:spLocks', 'a:picLocks', 'a:grpSpLocks', 'a:graphicFrameLocks', 'a:cxnSpLocks']
export function isLocked(
  shape: Element,
  what:
    | 'noMove'
    | 'noResize'
    | 'noRot'
    | 'noGrp'
    | 'noUngrp'
    | 'noChangeAspect'
    | 'noTextEdit'
    | 'noEditPoints'
    | 'noChangeShapeType',
): boolean {
  const about = elementsOf(shape).find((e) => e.name.startsWith('p:nv')),
    inside = about === undefined ? [] : elementsOf(about).flatMap(elementsOf)
  return inside.some((e) => lockNames.includes(e.name) && flagAt(e, what) === true)
}
