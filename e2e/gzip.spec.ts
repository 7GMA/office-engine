/** Gzip files of several members open whole, in the browser's own `DecompressionStream` (#857). */
import { expect, test } from 'bun:test'
import { gzipSync } from 'node:zlib'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = (name: string, body: Buffer, wait = true) =>
  viewer({ src: `gen/${name}`, name }, { wait, setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body, contentType: 'application/octet-stream' })) })

test('a CSV file of two members, and one of thousands', async () => {
  let v = await open('log.csv.gz', Buffer.concat([gzipSync('day,event\n1,start\n'), gzipSync('2,stop\n')]))
  await v.waitShown('B2', 'start')
  await v.waitShown('B3', 'stop')
  expect(v.errors).toEqual([])
  v = await open('many.csv.gz', Buffer.concat(Array.from({ length: 5000 }, (_, i) => gzipSync(`row ${i + 1},x\n`))))
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+End')
  await v.waitShown('A5000', 'row 5000')
  expect(v.errors).toEqual([])
})

test('a file cut short says that it is damaged, not that it could not be fetched', async () => {
  const file = Buffer.concat([gzipSync('day,event\n1,start\n'), gzipSync('2,stop\n')])
  const v = await open('cut.csv.gz', file.subarray(0, file.length - 5), false)
  await v.page.getByText('it is a gzip file that does not unpack').waitFor()
})
