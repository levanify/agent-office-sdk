import { readXml, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { changeBetween, withChange } from './chart-changes.ts'

const names = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const chart = (root: string, more: string): { readonly xml: ReturnType<typeof readXml> } => ({ xml: readXml(`<c:chartSpace ${names}${root}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val>${more}</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`) })
const foreign = '<c:extLst><c:ext uri="{1}"><v:own n="1"/></c:ext></c:extLst>', other = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="v"/></mc:AlternateContent>'

describe('what an edit of a chart records', () => {
  it.each([foreign, other])('H13 explains the short names that a piece uses, whatever it is put into', (more) => {
    const whole = chart(' xmlns:v="urn:example"', more), without = chart(' xmlns:v="urn:example"', ''), change = changeBetween(without, whole), plain = withChange(chart('', ''), change)
    expect(change.xml).toHaveLength(1)
    expect(writeXml(plain.xml, false)).toMatch(/<(?:c:ext|mc:AlternateContent|mc:Choice) [^>]*xmlns:v="urn:example"/)
    expect(changeBetween(whole, plain).xml).toEqual([])
  })
})
