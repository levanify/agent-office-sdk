import { spawn } from 'node:child_process'
import { mkdtemp, readdir, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { compareSheets } from './compare-sheets.mjs'
import { busy, framesJudged, gapsInSteps, load } from './frames-judged.mjs'
import { servePage } from './sheet-editor-page.mjs'

// bun --no-env-file --no-install packages/checks/run/sheet-editor-speed.mjs scroll|rest|letters|opening|slower
// It ends with 2 when the computer was too busy to decide, which is not a pass.
const asked = process.argv[2],
  pause = (ms) => new Promise((go) => setTimeout(go, ms)),
  half = (list) => [...list].sort((a, b) => a - b)[list.length >> 1]
let problems = 0,
  undecided = false
const test = (ok, text) => {
  if (!ok) problems++
  const log = ok ? console.log : console.error
  log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`)
}
const unsure = (text) => {
  undecided = true
  console.log(`  not decided  ${text}`)
}

const judged = (ok, text) => {
  if (ok || !busy()) test(ok, text)
  else unsure(`${text}. The computer was busy with something else (${load()})`)
}
async function scroll() {
  console.log('Scrolling 100,000 cells with formats, colour scales, bars and 12 charts')
  const served = await servePage()
  try {
    const { page } = await served.open('busy', { width: 1440, height: 900 })
    const ways = {
      'up and down': (i) => {
        document.querySelector('.ao-grid-scroll').scrollTop += 137 + (i % 3)
      },
      'while another person changes a cell in view ten times a second': (i) => {
        document.querySelector('.ao-grid-scroll').scrollTop += 137
        if (i % 6 === 0)
          globalThis.host.other([
            {
              edit: 'setCells',
              at: `Sheet1!B${Math.round(document.querySelector('.ao-grid-scroll').scrollTop / 20) + 12}`,
              values: [[i]],
            },
          ])
      },
    }
    for (const slower of [1, 4])
      for (const [name, way] of Object.entries(ways)) {
        const allowed = slower === 4 && name !== 'up and down' ? 30 : 0,
          begin = async () => {
            await page.evaluate(() => {
              document.querySelector('.ao-grid-scroll').scrollTop = 0
            })
            await pause(500)
          }
        const { verdict, says } = await framesJudged(page, () => gapsInSteps(page, way), {
            allowed,
            slower,
            begin,
            startWithin: slower === 1 ? 50 : 100,
          }),
          all = `${name}, with ${slower === 1 ? 'the whole processor' : 'a quarter of the processor'}: ${says}`
        if (verdict === 'not decided') unsure(`${all}. The computer was busy with something else (${load()})`)
        else test(verdict === 'good', all)
      }
  } finally {
    await served.close()
  }
}

async function rest() {
  console.log('Nobody touches anything')
  const served = await servePage(),
    folder = await mkdtemp(join(tmpdir(), 'sheet-rest-')),
    program =
      process.platform === 'darwin' ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : 'google-chrome'
  const chrome = spawn(
      program,
      [
        '--headless=new',
        `--user-data-dir=${folder}`,
        '--remote-debugging-port=0',
        '--no-first-run',
        '--window-size=1280,800',
        'about:blank',
      ],
      { stdio: ['ignore', 'ignore', 'pipe'] },
    ),
    sockets = []
  try {
    const place = await new Promise((go, not) => {
      let said = ''
      chrome.once('error', not)
      chrome.stderr.on('data', (part) => {
        said += part
        const found = /ws:\/\/([^/\s]+)/.exec(said)
        if (found !== null) go(`http://${found[1]}`)
      })
    })
    const tab = async (address) => {
      const made = await (await fetch(`${place}/json/new?${address}`, { method: 'PUT' })).json(),
        socket = new WebSocket(made.webSocketDebuggerUrl),
        waiting = new Map()
      let count = 0
      sockets.push(socket)
      await new Promise((go) => {
        socket.onopen = go
      })
      socket.onmessage = ({ data }) => {
        const said = JSON.parse(data)
        waiting.get(said.id)?.(said.result)
      }
      const send = (method, params = {}) =>
        new Promise((go) => {
          const id = ++count
          waiting.set(id, go)
          socket.send(JSON.stringify({ id, method, params }))
        })
      const run = async (expression) => {
        const { result, exceptionDetails } = await send('Runtime.evaluate', {
          expression,
          awaitPromise: true,
          returnByValue: true,
        })
        if (exceptionDetails !== undefined)
          throw new Error(exceptionDetails.exception?.description ?? exceptionDetails.text)
        return result.value
      }
      return {
        send,
        run,
        front: async () => {
          await fetch(`${place}/json/activate/${made.id}`)
          await pause(400)
        },
      }
    }
    const page = await tab(served.address),
      other = await tab('about:blank')
    await page.front()
    await page.send('Performance.enable')
    for (let i = 0; i < 100 && (await page.run('globalThis.ready')) !== true; i++) await pause(100)
    await page.run("openFixture('small')")
    await pause(1_000)
    await page.run(
      '{ globalThis.drawn = 0; const pen = CanvasRenderingContext2D.prototype, { fillRect } = pen; pen.fillRect = function (...box) { globalThis.drawn++; return fillRect.apply(this, box) } }',
    )
    const work = async () => {
      const now = async () =>
          (await page.send('Performance.getMetrics')).metrics.find((m) => m.name === 'TaskDuration').value,
        before = await now(),
        drawn = await page.run('globalThis.drawn')
      await pause(4_000)
      return { ms: ((await now()) - before) * 250, drawn: (await page.run('globalThis.drawn')) - drawn }
    }
    const says = ({ ms, drawn }) => `${ms.toFixed(1)} ms of work in a second, ${drawn} things drawn`
    await page.run(`document.querySelector('input[aria-label="Go to a cell or a name"]').focus()`)
    await page.send('Input.insertText', { text: 'E13' })
    for (const type of ['keyDown', 'keyUp'])
      await page.send('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 })
    await pause(600)
    const chosen = await work()
    test(
      (await page.run("document.activeElement.getAttribute('aria-label')")) === 'Cell E13' &&
        chosen.ms < 5 &&
        chosen.drawn === 0,
      `A chosen cell: ${says(chosen)}`,
    )
    await page.run(
      `globalThis.host.others([{ id: 'u_ben', name: 'Ben', colour: '#b45309', connection: 'c_2', place: globalThis.host.lastHere }])`,
    )
    await pause(3_600)
    const company = await work()
    test(company.ms < 5 && company.drawn === 0, `Somebody else is here and does nothing: ${says(company)}`)
    await page.send('Input.insertText', { text: '7' })
    await pause(600)
    const caret = await work()
    test(
      (await page.run('document.activeElement.value')) === '7' && caret.ms < 5 && caret.drawn === 0,
      `A caret that blinks in a cell: ${says(caret)}`,
    )
    for (const type of ['keyDown', 'keyUp'])
      await page.send('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await other.front()
    test((await page.run('document.visibilityState')) === 'hidden', 'The tab is really hidden behind another one')
    const hidden = await work()
    test(hidden.ms < 5 && hidden.drawn === 0, `A hidden tab: ${says(hidden)}`)
    const before = await page.run('globalThis.drawn')
    for (let i = 0; i < 40; i++) {
      await page.run(`{ globalThis.host.other([{ edit: 'setCells', at: 'Model!C5', values: [[${500 + i}]] }]) }`)
      await pause(20)
    }
    await pause(500)
    test(
      (await page.run('globalThis.drawn')) === before,
      'Forty changes by another person while it is hidden draw nothing',
    )
    await page.front()
    await pause(500)
    const seen = await page.run(
      "[...document.querySelectorAll('[role=gridcell]')].find((c) => /-r5c3$/.test(c.id))?.textContent.trim()",
    )
    test(
      seen === '539.0' && (await page.run('globalThis.drawn')) > before,
      `Back in front, the last of them is on the screen: ${seen}`,
    )
  } finally {
    for (const socket of sockets) socket.close()
    const ended = new Promise((go) => {
      chrome.once('exit', go)
    })
    chrome.kill()
    await ended
    await served.close()
    await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 })
  }
}

async function letters() {
  console.log('From a key to the picture of it, in 100,000 cells')
  const served = await servePage()
  try {
    const { page } = await served.open('large', { width: 1440, height: 900 })
    await page.evaluate(() => {
      globalThis.times = []
      document.querySelector('textarea.ao-sheet-field').addEventListener(
        'keydown',
        () => {
          const from = performance.now()
          requestAnimationFrame(() => {
            const port = new MessageChannel()
            port.port1.onmessage = () => {
              globalThis.times.push(performance.now() - from)
            }
            port.port2.postMessage('')
          })
        },
        true,
      )
    })
    await page.mouse.click(300, 300)
    await pause(400)
    const took = async (keys, between) => {
      const each = []
      for (const key of keys) {
        await page.evaluate(() => {
          globalThis.times = []
        })
        await page.keyboard.press(key)
        await pause(between)
        each.push(...(await page.evaluate(() => globalThis.times)))
      }
      return each.sort((a, b) => a - b)
    }
    const says = (list) =>
      `${list.length} timed, ${half(list)?.toFixed(0)} ms in the middle, ${list.at(-1)?.toFixed(0)} at most`
    const typed = await took(
        [...'Revenue after tax 123'].slice(0, 20).map((letter) => (letter === ' ' ? 'Space' : letter)),
        120,
      ),
      [entered, arrows] = [
        await took(
          Array.from({ length: 10 }, (_, i) => (i % 2 === 0 ? 'Enter' : '7')),
          200,
        ),
        await took(
          Array.from({ length: 20 }, () => 'ArrowDown'),
          60,
        ),
      ]
    test(typed.length === 20, 'Each of 20 letters was timed')
    judged(typed.at(-1) <= 50, `A letter, the slowest of 20 within 50 ms: ${says(typed)}`)
    judged(
      entered.length === 10 && entered.at(-1) <= 100,
      `Enter and the letter after it within 100 ms: ${says(entered)}`,
    )
    judged(arrows.length === 20 && arrows.at(-1) <= 50, `An arrow within 50 ms: ${says(arrows)}`)
  } finally {
    await served.close()
  }
}
async function opening() {
  console.log('The largest real models, only timed')
  const folder = fileURLToPath(new URL('../../../test-files/', import.meta.url)),
    files = await Promise.all(
      (await readdir(folder))
        .filter((name) => name.endsWith('.xlsx') && !name.startsWith('~'))
        .map(async (name) => ({ name, size: (await stat(join(folder, name))).size })),
    ),
    served = await servePage()
  try {
    test(files.length > 0, `${files.length} models are there`)
    for (const { name } of files.sort((a, b) => b.size - a.size).slice(0, 3)) {
      const { page, errors, close } = await served.open(undefined, { width: 1440, height: 900 }),
        ms = await page.evaluate(async (what) => {
          const from = performance.now(),
            frame = () => new Promise((go) => requestAnimationFrame(go))
          await globalThis.openFixture(what)
          await frame()
          await frame()
          return performance.now() - from
        }, name)
      test(
        await page
          .locator('[role=gridcell]')
          .first()
          .waitFor({ state: 'attached', timeout: 10_000 })
          .then(
            () => errors.length === 0,
            () => false,
          ),
        `${errors.length} errors, and cells are there`,
      )
      judged(ms <= 5_000, `A large model is open after ${(ms / 1_000).toFixed(1)} s, and the limit is 5`)
      await close()
    }
  } finally {
    await served.close()
  }
}

const groups = { scroll, rest, letters, opening, slower: () => compareSheets({ test, judged, half }) }
for (const [name, go] of Object.entries(groups)) if (asked === undefined || asked === name) await go()
console.log(`${problems} problems${undecided ? ', and something was not decided because the computer was busy' : ''}`)
process.exitCode = problems > 0 ? 1 : undecided ? 2 : 0
