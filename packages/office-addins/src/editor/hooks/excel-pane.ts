import { isRefusal } from '@office/core'
import { openExcel, type ExcelRuntime, type OfficeRuntime } from '../../excel/excel.ts'
import type { Selection } from '../../model/selection.ts'

declare const Office: OfficeRuntime | undefined
declare const Excel: ExcelRuntime | undefined

function tableOf(snapshot: Selection) {
  const table = document.createElement('table')
  table.createCaption().textContent = snapshot.address
  for (const [r, row] of snapshot.rows.slice(0, 10).entries()) {
    const line = table.insertRow()
    for (const [c, cell] of row.slice(0, 6).entries()) {
      const target = line.insertCell()
      target.textContent = cell.text
      target.title = [cell.kind, cell.value, cell.formula, cell.format].join(' · ')
      target.dataset['hidden'] = String(snapshot.hiddenRows[r] || snapshot.hiddenColumns[c])
    }
  }
  return table
}

async function start() {
  const support = document.getElementById('support'), preview = document.getElementById('preview'), status = document.getElementById('status')
  const read = document.getElementById('read'), insert = document.getElementById('insert')
  if (!support || !preview || !status || !(read instanceof HTMLButtonElement) || !(insert instanceof HTMLButtonElement)) return
  if (typeof Office !== 'undefined') await Office.onReady()
  const pane = await openExcel(typeof Office === 'undefined' ? undefined : Office, typeof Excel === 'undefined' ? undefined : Excel)
  if (isRefusal(pane)) {
    support.textContent = pane.message
    return
  }
  support.textContent = ['Excel', pane.platform, 'ExcelApi 1.2', pane.writable ? 'Local' : 'Read only'].join(' · ')
  read.disabled = false
  read.onclick = async () => {
    read.disabled = true
    insert.disabled = true
    preview.replaceChildren()
    status.textContent = 'Reading selection…'
    const result = await pane.read()
    read.disabled = false
    if (isRefusal(result)) {
      status.textContent = result.message
      return
    }
    preview.replaceChildren(tableOf(result))
    status.textContent = result.rows.length + ' rows × ' + result.hiddenColumns.length + ' columns. Preview up to 10 × 6. Shaded cells are hidden in Excel.'
    insert.disabled = !pane.writable
    insert.onclick = async () => {
      read.disabled = true
      insert.disabled = true
      status.textContent = 'Checking selection…'
      const chart = await pane.insert(result)
      status.textContent = isRefusal(chart) ? chart.message : 'Inserted ' + chart.name + ' in this worksheet.'
      read.disabled = false
    }
  }
}

void start().catch(() => {
  const support = document.getElementById('support')
  if (support) support.textContent = 'Excel is unavailable. Reopen this pane in Excel.'
})
