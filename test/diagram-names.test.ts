import { describe, expect, test } from 'bun:test'
import { renderDiagrams, type DiagramLang } from '../src/core/diagram'

const texts = (svg: string) =>
  [...svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'))

/** the words of the one drawing of `source`, and its note */
function drawn(lang: DiagramLang, source: string) {
  const [r, ...more] = renderDiagrams(lang, source)
  expect(more).toEqual([])
  return { words: texts(r.svg), note: r.note, svg: r.svg, w: r.w, h: r.h }
}
const uml = (s: string) => drawn('plantuml', `@startuml\n${s}\n@enduml`)
const mermaid = (s: string) => drawn('mermaid', s)

describe('a label in << >> (#1365)', () => {
  test('PlantUML: on the arrows of use cases and classes', () => {
    const cases = uml('(A) ..> (B) : <<include>>\n(C) ..> (A) : <<extend>>\n(D) ..> (A) : << use >>')
    for (const word of ['«include»', '«extend»', '«use»']) expect(cases.words).toContain(word)
    expect(cases.note).toBeUndefined()
    expect(uml('class X\nclass Y\nX ..> Y : <<use>>').words).toContain('«use»')
    expect(uml('[Web] --> [API] : <<HTTPS>> port 443').words).toContain('«HTTPS» port 443')
  })

  test('PlantUML: on messages, in states, actions and notes', () => {
    expect(uml('A -> B : <<create>>').words).toContain('«create»')
    const states = uml('[*] --> S : <<go>>\nS : <<in>> x').words
    expect(states).toContain('«go»')
    expect(states).toContain('«in» x')
    expect(uml('start\n:<<input>> Read;\nstop').words).toContain('«input» Read')
    expect(uml('class A\nnote right of A : see <<entity>>').words).toContain('see «entity»')
  })

  test('Mermaid: on the lines of every kind', () => {
    expect(mermaid('stateDiagram-v2\n  A --> B : <<go>>').words).toContain('«go»')
    expect(mermaid('classDiagram\n  A --> B : <<use>>').words).toContain('«use»')
    expect(mermaid('erDiagram\n  A ||--o{ B : "<<has>>"').words).toContain('«has»')
    expect(mermaid('sequenceDiagram\n  A->>B: <<create>>').words).toContain('«create»')
    expect(mermaid('flowchart LR\n  A["<<service>><br>Name"] -->|"<<uses>>"| B').words).toEqual(expect.arrayContaining(['«service»', 'Name', '«uses»']))
  })

  test('the way a label is read is no part of it, and shifts and generics are no such label', () => {
    const words = uml('class A\nA --> B : drives >\nA --> C : < owns\nA --> D : << use >> >\nA --> E : 1 << 2 and 3 >> 1').words
    for (const word of ['drives', 'owns', '«use»', '1 << 2 and 3 >> 1']) expect(words).toContain(word)
    expect(uml('A -> B : a < b and c > d').words).toContain('a < b and c > d')
  })

  test('a long line of brackets takes no time', () => {
    const began = performance.now()
    for (const label of ['<<'.repeat(1900), '<< a' + ' '.repeat(3800), '<<a '.repeat(900), '<<' + ' '.repeat(3800) + '>'])
      uml(`class A\nA --> B : ${label}`)
    expect(performance.now() - began).toBeLessThan(1500)
  })
})
