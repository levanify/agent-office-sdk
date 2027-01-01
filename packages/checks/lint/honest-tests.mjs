import { ts } from './parse.mjs'
import { isTest } from './places.mjs'
import { K, isText, said } from './nodes.mjs'

export const honestTests = {
  id: 'honest-tests',
  stops: 'Tests that cannot fail',
  visit: (n, { file }) => {
    if (!isTest(file)) return
    if (ts.isImportSpecifier(n) && n.propertyName?.text === 'builtPage')
      return 'Keep the name builtPage, so that the rule about its place can see it'
    if (!ts.isCallExpression(n)) return
    const name = said(n.expression)
    if (/^(vi|jest)\.(mock|doMock|fn|spyOn)$/.test(name))
      return 'Do not replace our own code in a test. Use the real thing. What cannot run here has a stand-in in checks'
    if (
      /\.toThrow(Error)?$/.test(name) &&
      n.arguments[0] &&
      (isText(n.arguments[0]) || ts.isRegularExpressionLiteral(n.arguments[0]))
    )
      return 'Wording may change. Check the reason code'
    if (
      name === 'expect' &&
      n.arguments[0] &&
      (ts.isLiteralExpression(n.arguments[0]) || [K.TrueKeyword, K.FalseKeyword].includes(n.arguments[0].kind))
    )
      return 'This is always the same, whatever the code does. Check what the code gave back'
    if (name === 'expect' && !(ts.isPropertyAccessExpression(n.parent) && n.parent.expression === n))
      return 'Nothing is compared here. Say what it must be'
    if (name === 'expect') {
      let last = n.parent
      while (ts.isPropertyAccessExpression(last.parent) && last.parent.expression === last) last = last.parent
      if (!(ts.isCallExpression(last.parent) && last.parent.expression === last))
        return 'This names a comparison and does not make it. Add the brackets'
    }
    if (
      ts.isPropertyAccessExpression(n.expression) &&
      ts.isCallExpression(n.expression.expression) &&
      said(n.expression.expression.expression) === 'expect' &&
      n.arguments.length === 1 &&
      n.arguments[0].getText() === n.expression.expression.arguments[0]?.getText()
    )
      return 'This compares something with itself. Say what it must be'
    if (/^(it|test|describe)(\.\w+)*\.(skip|only|todo|fails|skipIf|runIf)$/.test(name))
      return 'Every test runs, every time. Fix it, or ask for its line in the spec to be removed'
    if (name === 'builtPage' && ts.findAncestor(n, ts.isFunctionLike))
      return 'A build takes minutes beside other tests, and would use up the time of this one. Build the page at the top of the file'
    if (/^(it|test)$/.test(name) && !/\b(expect|judge)\w*\(/.test(n.arguments[1]?.getText() ?? ''))
      return 'This test checks nothing. Say what must be true'
    if (
      /^(it|test)$/.test(name) &&
      n.arguments[0] &&
      isText(n.arguments[0]) &&
      (!/^[A-Z]\d\d /.test(n.arguments[0].text) ||
        /\[cap:/i.test(n.arguments[0].text.replaceAll(/\[cap:[A-Z][A-Z0-9_-]+\]/g, '')))
    )
      return 'Start the name with the line it proves in capabilities.md, such as S02, and use [cap:SH-01] for expanded IDs'
  },
  at: 'packages/sheet/src/model/rows.test.ts',
  wrong: [
    "it('refuses N05', () => { expect(open()).toBe(1) })",
    "it('N05 refuses [cap:bad id]', () => { expect(open()).toBe(1) })",
    "vi.mock('../layout/lines.ts')",
    "it('S01 refuses', () => { expect(go).toThrow('No such row') })",
    "it('S01 refuses', () => { expect(go).toThrow(/No such row/) })",
    "const s = 'S01 x'\nit.skip(s, () => {})",
    "it.skipIf(slow)('S01 x', () => {})",
    "it('S01 x', () => { [1].length })",
    "it('works', () => { expect(cell()).toBe(1) })",
    "it('S01 sets a cell', () => { expect(1) })",
    "it('S01 sets a cell', () => { expect(1).toBe(1) })",
    "it('S01 sets a cell', () => { expect(cell()) })",
    "it('S01 sets a cell', () => { expect(save).toBe(save) })",
    "it('S01 sets a cell', () => { expect(cell()).toBe })",
    "it('S01 sets a cell', () => { expect(cell()).not.toBeNull })",
    "it('S01 opens', async () => { expect(await open(await builtPage('app'))).toBe(1) })",
    "import { builtPage as made } from './built-pages.ts'",
  ],
  right: [
    "it('S01 sets a cell', () => { expect(cell()).toBe(1) })",
    "it('S01 sets a cell', () => { expect(cell()).not.toBe(2) })",
    'for (const c of cases) it(c.covers, () => { judge(c) })',
    "it('S01 reads on', () => { reader.skip(4); expect(reader.at).toBe(4) })",
    "const page = await builtPage('app')\nit('S01 opens', () => { expect(open(page)).toBe(1) })",
  ],
}
