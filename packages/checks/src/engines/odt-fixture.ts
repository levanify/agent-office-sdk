import { bytesOfText, packFiles } from '@office/ooxml'

const type = 'application/vnd.oasis.opendocument.text'
const base = 'urn:oasis:names:tc:opendocument:xmlns:'
const spaces = `xmlns:d="${base}office:1.0" xmlns:s="${base}style:1.0" xmlns:x="${base}text:1.0" xmlns:t="${base}table:1.0" xmlns:g="${base}drawing:1.0" xmlns:v="${base}svg-compatible:1.0" xmlns:c="${base}xsl-fo-compatible:1.0" xmlns:l="http://www.w3.org/1999/xlink"`
export const dot = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='),
  (letter) => letter.charCodeAt(0),
)
const styles = `<s:default-style s:family="paragraph"><s:text-properties s:font-name="Liberation Serif" c:font-size="12pt"/></s:default-style>
<s:style s:name="Standard" s:family="paragraph"/>
<s:style s:name="Heading_20_1" s:display-name="Heading 1" s:family="paragraph" s:parent-style-name="Standard" s:default-outline-level="1"><s:text-properties c:font-size="18pt" c:font-weight="bold"/></s:style>
<s:style s:name="Pull_20_quote" s:display-name="Pull quote" s:family="paragraph" s:parent-style-name="Standard"><s:paragraph-properties c:margin-left="1cm" c:text-align="center" c:margin-bottom="0.2in"/><s:text-properties c:color="#aa3300" c:font-style="italic"/></s:style>
<s:style s:name="Strong" s:family="text"><s:text-properties c:font-weight="bold"/></s:style>
<x:list-style s:name="Steps"><x:list-level-style-number x:level="1" s:num-format="1" s:num-suffix=")" x:start-value="3"><s:list-level-properties x:list-level-position-and-space-mode="label-alignment"><s:list-level-label-alignment c:margin-left="1cm" c:text-indent="-0.5cm"/></s:list-level-properties></x:list-level-style-number><x:list-level-style-bullet x:level="2" x:bullet-char="•"/></x:list-style>`
const pages = `<d:automatic-styles><s:page-layout s:name="A5"><s:page-layout-properties c:page-width="148mm" c:page-height="210mm" c:margin-top="1in" c:margin-bottom="1in" c:margin-left="0.5in" c:margin-right="0.5in"/></s:page-layout></d:automatic-styles>
<d:master-styles><s:master-page s:name="Standard" s:page-layout-name="A5"><s:header><x:p>Internal plan</x:p></s:header><s:footer><x:p>Page <x:page-number>1</x:page-number></x:p></s:footer></s:master-page></d:master-styles>`
const automatic = `<s:style s:name="P1" s:family="paragraph" s:parent-style-name="Standard"><s:paragraph-properties c:break-before="page"/></s:style>
<s:style s:name="T1" s:family="text"><s:text-properties c:font-weight="bold" c:background-color="#ffff00" s:text-underline-style="solid"/></s:style>
<s:style s:name="Wide" s:family="table-column"><s:table-column-properties s:column-width="2in"/></s:style>
<s:style s:name="Shaded" s:family="table-cell"><s:table-cell-properties c:background-color="#dde8cb" c:border="0.5pt solid #333333"/></s:style>`
export const story = `<x:h x:style-name="Heading_20_1" x:outline-level="1">Launch
   plan</x:h>
<x:p x:style-name="Pull_20_quote">Ship <x:span x:style-name="T1">on time</x:span><x:s x:c="2"/>and<x:tab/>safely, see <x:a l:href="https://example.com/a?b=1&amp;c=2">the plan</x:a>.</x:p>
<x:list x:style-name="Steps"><x:list-item><x:p>Draft</x:p><x:list><x:list-item><x:p>Review</x:p></x:list-item></x:list></x:list-item><x:list-item><x:p>Publish</x:p></x:list-item></x:list>
<x:p x:style-name="P1">Budget</x:p>
<t:table t:name="Costs"><t:table-column t:style-name="Wide" t:number-columns-repeated="2"/><t:table-column/>
<t:table-header-rows><t:table-row><t:table-cell t:style-name="Shaded" t:number-columns-spanned="2"><x:p>Item</x:p></t:table-cell><t:covered-table-cell/><t:table-cell><x:p>Cost</x:p></t:table-cell></t:table-row></t:table-header-rows>
<t:table-row><t:table-cell t:number-rows-spanned="2"><x:p>Travel</x:p></t:table-cell><t:table-cell><x:p>Outer</x:p><t:table><t:table-column t:number-columns-repeated="2"/><t:table-row><t:table-cell><x:p>Rail</x:p></t:table-cell><t:table-cell><x:p>40</x:p></t:table-cell></t:table-row></t:table></t:table-cell><t:table-cell><x:p>90</x:p></t:table-cell></t:table-row>
<t:table-row><t:covered-table-cell/><t:table-cell><x:p>Hotel</x:p></t:table-cell><t:table-cell><x:p>120</x:p></t:table-cell></t:table-row></t:table>
<x:p>Total<x:note x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body><x:p>Excluding tax</x:p></x:note-body></x:note> <g:frame v:width="1in" v:height="0.5in"><g:image l:href="Pictures/dot.png"/><v:title>Dot</v:title></g:frame></x:p>`

export interface Changes {
  readonly body?: string
  readonly media?: string
  readonly files?: readonly (readonly [string, string])[]
  readonly listed?: string
}
export function odtFixture({ body = story, media = type, files = [], listed = '' }: Changes = {}): Uint8Array {
  const entry = (path: string, kind: string) => `<m:file-entry m:full-path="${path}" m:media-type="${kind}"/>`
  const text = (path: string, content: string) => ({ path, bytes: bytesOfText(content), squeeze: true })
  return packFiles([
    { path: 'mimetype', bytes: bytesOfText(media), squeeze: false },
    text(
      'META-INF/manifest.xml',
      `<m:manifest xmlns:m="${base}manifest:1.0">${entry('/', media)}${entry('content.xml', 'text/xml')}${entry('styles.xml', 'text/xml')}${entry('Pictures/dot.png', 'image/png')}${listed}</m:manifest>`,
    ),
    text('styles.xml', `<d:document-styles ${spaces}><d:styles>${styles}</d:styles>${pages}</d:document-styles>`),
    text(
      'content.xml',
      `<d:document-content ${spaces}><d:automatic-styles>${automatic}</d:automatic-styles><d:body><d:text>${body}</d:text></d:body></d:document-content>`,
    ),
    { path: 'Pictures/dot.png', bytes: dot, squeeze: false },
    ...files.map(([path, content]) => text(path, content)),
  ])
}
