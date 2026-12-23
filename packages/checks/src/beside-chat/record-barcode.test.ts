import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const zeros =
  '101 0001101 0111101 0101111 0001101 0001101 0001101 01010 1101100 1110100 1100110 1011100 1001110 1101100 101'
const other =
  '101 0001101 0100111 0101111 0111101 0001001 0110011 01010 1000010 1000010 1000010 1110100 1000010 1100110 101'

it('U02 A09 scans real EAN-13 image pixels locally and shows the exact code in a second browser session [cap:RT-09]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField'].map((name) => ['edit records ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    contactTables: true,
    scalarFields: true,
    announced: { ...current, announced: { ...current.announced, ...announcements } },
  })
  try {
    const company = await site.found()
    const id = idIn(await company.boss.do('create', { type: 'records', in: company.shared, title: 'Store' }))
    const { page, problems } = await site.as(company.boss, '/files/' + id)
    const viewer = await site.as(await joins(site.office, company, 'second', 'viewer'), '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    const scan = input('Scan SKU')
    const photo = async (codes: readonly string[], rotated = false) => {
      const data = await page.evaluate(
        ({ codes, rotated }) => {
          const canvas = document.createElement('canvas')
          const long = 480,
            short = 120 * codes.length
          canvas.width = rotated ? short : long
          canvas.height = rotated ? long : short
          const ctx = canvas.getContext('2d')
          if (ctx === null) throw Error('No canvas')
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(0, 0, canvas.width, canvas.height)
          if (rotated) {
            ctx.translate(0, long)
            ctx.rotate(-Math.PI / 2)
          }
          ctx.fillStyle = '#111111'
          codes.forEach((code, index) => {
            Array.from(code.replaceAll(' ', '')).forEach((bar, i) => {
              if (bar === '1') ctx.fillRect(46 + i * 4, index * 120 + 6, 4, 108)
            })
          })
          return canvas.toDataURL(rotated ? 'image/jpeg' : 'image/png').split(',')[1]
        },
        { codes, rotated },
      )
      if (data === undefined) throw Error('No image')
      return Buffer.from(data, 'base64')
    }
    const upload = (buffer: Buffer, jpeg = false) =>
      scan.setInputFiles({ name: jpeg ? 'sku.jpg' : 'sku.png', mimeType: jpeg ? 'image/jpeg' : 'image/png', buffer })
    await button('New table').click()
    await input('Field 2 name').fill('SKU')
    await input('Field 2 type').selectOption('barcode')
    await input('Field 2 required').check()
    await button('Create table').click()
    await saved(page)
    await button('Add contact').click()
    await input('Name').fill('Parcel')
    expect(await scan.getAttribute('capture')).toBe('environment')
    await input('SKU').fill('0036000291453')
    await button('Save contact').click()
    expect(await editor.getByRole('alert').innerText()).toContain('SKU')
    await input('SKU').fill('4006381333931')
    const error = async (buffer: Buffer, text: string) => {
      await upload(buffer)
      await editor.getByRole('alert').filter({ hasText: text }).waitFor()
      expect(await input('SKU').inputValue()).toBe('4006381333931')
    }
    const valid = await photo([zeros])
    await error(valid.subarray(0, 36), 'PNG or JPEG')
    const oversize = Buffer.from(valid)
    oversize.writeUInt32BE(1000000, 16)
    await error(oversize, '16 megapixels')
    await error(await photo([zeros.replace('1101100 101', '1000010 101')]), 'valid EAN-13')
    await error(await photo([zeros, other]), 'one code')
    await upload(valid)
    await button('Use 0036000291452').waitFor()
    expect(await input('SKU').inputValue()).toBe('4006381333931')
    await button('Use 0036000291452').click()
    expect(await input('SKU').inputValue()).toBe('0036000291452')
    await button('Save contact').click()
    await saved(page)
    await viewer.page.getByRole('button', { name: 'View Parcel' }).click()
    const otherSku = viewer.page.getByLabel('SKU', { exact: true })
    expect(await otherSku.inputValue()).toBe('0036000291452')
    expect(await viewer.page.getByLabel('Scan SKU', { exact: true }).count()).toBe(0)
    await button('Edit Parcel').click()
    await upload(await photo([other], true), true)
    await button('Use 4006381333931').click()
    await button('Save contact').click()
    await until(() => otherSku.inputValue(), '4006381333931')
    await button('Undo').click()
    await until(() => otherSku.inputValue(), '0036000291452')
    await button('Redo').click()
    await until(() => otherSku.inputValue(), '4006381333931')
    expect([...problems, ...viewer.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
