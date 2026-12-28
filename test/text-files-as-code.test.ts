import { describe, expect, test } from 'bun:test'
import { plainFormat } from '../src/core/plain'
import { languageOfFile } from '../src/core/syntax'
import { importFile, OPEN_ACCEPT } from '../src/react/file/importFile'

const enc = (s: string) => new TextEncoder().encode(s)
const gzip = async (s: string) => new Uint8Array(await new Response(new Blob([s]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer())
const PAGE = '<h1>Title</h1>\n<p>Text</p>\n'
const ROWS = 'x = f(a, b)\ny = g(c, d)\n'

describe('text files whose extension is no page and no table (#388)', () => {
  // the files of the issue, with what each was taken for
  const files: [name: string, text: string, language: string | undefined][] = [
    ['a.php', '<?php\n$x = "<b>bold</b>";\n$total = 1234.5;\necho $x . $total;\n', 'php'],
    ['view.php', '<?php $t = 1 ?>\n<h1><?= $t ?></h1>\n', 'php'],
    ['pair.rb', ROWS, 'ruby'],
    ['data.jsonl', '{"id":1,"name":"Alpha","total":1234.5}\n{"id":2,"name":"Beta","total":2}\n', 'json'],
    ['b.swift', ROWS, 'swift'],
    ['a.lua', ROWS, 'lua'],
    ['Dockerfile', 'FROM a, b\nRUN a, b\n', 'dockerfile'],
    ['src/Makefile', 'all: a, b\n\techo a, b\n', 'makefile'],
    ['.env', 'A=1,2\nB=3,4\n', 'shell'],
    ['.gitignore', 'node_modules\n', 'text'],
    ['nginx.conf', 'server {\n}\n', 'nginx'],
    ['main.tf', 'a = [1, 2]\n', 'terraform'],
    ['a.proto', 'syntax = "proto3";\n', 'protobuf'],
    ['a.kt', 'fun main() {}\n', 'kotlin'],
    ['a.ps1', 'Write-Host 1\n', 'powershell'],
    ['A.BAT', '@echo off\r\n', 'batch'],
    // names in no list
    ['go.sum', ROWS, undefined],
    ['prog.cbl', PAGE, undefined],
    ['.env.local', 'A=1,2\nB=3,4\n', undefined],
  ]
  test('are code', () => {
    for (const [name, text, language] of files) {
      expect([name, plainFormat(name, '', enc(text), true)]).toEqual([name, 'code'])
      expect([name, plainFormat(name, 'text/plain', enc(text), true)]).toEqual([name, 'code'])
      expect([name, languageOfFile(name)]).toEqual([name, language])
    }
  })

  test('also empty, gzip-compressed, and by File → Open', async () => {
    expect(plainFormat('.gitignore', '', new Uint8Array(0), true)).toBe('code')
    expect(plainFormat('a.php.gz', '', await gzip(PAGE), true)).toBe('code')
    expect(plainFormat('a.php.gz', '', enc(PAGE), true)).toBe('code')
    expect(OPEN_ACCEPT.split(',')).toContain('.php')
    expect(await importFile(new File([PAGE], 'a.php'), (n) => n)).toMatchObject({ name: 'a.php', converted: true })
  })

  test('the type a server gives comes first: `export.php` is also the address of what it makes', () => {
    expect(plainFormat('page.php', 'text/html; charset=utf-8', enc(PAGE), true)).toBe('html')
    expect(plainFormat('export.php', 'text/csv', enc('a,b\n1,2\n'), true)).toBe('csv')
    // (an old "Export to Excel": a page served as a workbook)
    expect(plainFormat('export.php', 'application/vnd.ms-excel', enc('<table><tr><td>1</td></tr></table>'), true)).toBe('html')
    expect(plainFormat('feed.php', 'application/json', enc('{}'), true)).toBe('code')
    expect(languageOfFile('feed.php', 'application/json')).toBe('json')
    // the program itself as some systems name its type
    expect(plainFormat('a.php', 'application/x-httpd-php', enc(PAGE), true)).toBe('code')
  })

  test('what has no extension, or one that does not tell, is still what it looks like', () => {
    for (const name of [undefined, 'blob', 'Report 12.2026', 'export v1.2', 'table.dat', 'Mr. Smith']) {
      expect([name, plainFormat(name, '', enc('a,b\n1,2\n'), true)]).toEqual([name, 'csv'])
      expect([name, plainFormat(name, '', enc(PAGE), true)]).toEqual([name, 'html'])
      expect([name, plainFormat(name, 'text/plain', enc('words'), true)]).toEqual([name, 'text'])
    }
    expect(plainFormat('page.shtml', '', enc(PAGE), true)).toBe('html')
    expect(plainFormat('old.xls', '', enc('a\tb\n1\t2\n'), true)).toBe('tsv')
    expect(plainFormat('notes.txt', '', enc(ROWS), true)).toBe('text')
    // a drawing and a diagram say what they are
    expect(plainFormat('logo.unknown', '', enc('<svg xmlns="http://www.w3.org/2000/svg"/>'), true)).toBe('svg')
    expect(plainFormat('flow.unknown', '', enc('graph TD\nA --> B'), true)).toBe('mermaid')
    // a binary file is not code, whatever its name
    expect(plainFormat('a.lua', '', new Uint8Array([0x1b, 0x4c, 0, 1]), true)).toBeNull()
  })
})
