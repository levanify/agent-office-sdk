import { elementsOf, readXml, type Element } from '@office/ooxml'

export interface Problem {
  readonly file: string
  readonly title?: string
  readonly why: string
}
function* failuresIn(node: Element): Generator<Problem> {
  const { file, name } = node.attributes
  for (const child of elementsOf(node))
    if (child.name !== 'failure' && child.name !== 'error') yield* failuresIn(child)
    else if (file !== undefined)
      yield {
        file,
        ...(name === undefined || name === '' ? {} : { title: name }),
        why: (child.attributes['message'] ?? 'It failed').trim(),
      }
}
export const problemsIn = (raw: string): readonly Problem[] => (raw === '' ? [] : [...failuresIn(readXml(raw))])
const inOneLine = (text: string): string => text.replaceAll(/\s+/g, ' ').slice(0, 300)
export const asAnnotation = ({ file, title = '', why }: Problem): string =>
  `::error file=${file}::${inOneLine(`${title}: ${why}`).replaceAll('%', '%25')}\n`
export const asSummary = (problems: readonly Problem[]): string =>
  ['| Failing test file | Test | Reason |', '| --- | --- | --- |']
    .concat(
      problems.map(
        ({ file, title = '', why }) =>
          `| ${[file, title, why].map((text) => inOneLine(text).replaceAll('|', '\\|').replaceAll('<', '&lt;')).join(' | ')} |`,
      ),
    )
    .join('\n') + '\n'
