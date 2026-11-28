import type { IrNode, SlideIr } from './ir'
import JSZip from 'jszip'
import PptxGenJS from 'pptxgenjs'
import { describe, expect, it } from 'vitest'
import { groupClickSteps, mergeClickSteps, timingXml } from './animate'
import { buildPptx } from './build'

const BLACK = { r: 0, g: 0, b: 0, a: 1 }

// A 1x1 PNG, so `pptxgenjs` has a real picture to embed.
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

let sourceId = 0

function text(label: string, y = 0): IrNode {
  return {
    kind: 'text',
    // Different on every call, as it is for the same element in two steps.
    sourceId: ++sourceId,
    rect: { x: 0, y, w: 200, h: 40 },
    elementRect: { x: 0, y, w: 200, h: 40 },
    lineCount: 1,
    align: 'left',
    lineHeight: 40,
    runs: [
      {
        text: label,
        fontSize: 32,
        fontFamily: 'Arial',
        color: BLACK,
      },
    ],
  }
}

function step(no: number, clickIndex: number, nodes: IrNode[], extra: Partial<SlideIr> = {}): SlideIr {
  return {
    no,
    clickIndex,
    containerId: `${no}-${clickIndex}`,
    size: { w: 980, h: 552 },
    nodes,
    ...extra,
  }
}

function labels(merged: ReturnType<typeof mergeClickSteps>): string[] {
  return merged.items.map(item => item.node.kind === 'text'
    ? item.node.runs[0].text
    : item.node.kind)
}

describe('mergeClickSteps', () => {
  it('draws a node shared by every step once, with no effect', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('title'),
      ]),
      step(1, 1, [
        text('title'),
        text('one', 50),
      ]),
      step(1, 2, [
        text('title'),
        text('one', 50),
        text('two', 100),
      ]),
    ])
    expect(labels(merged)).toEqual(['title', 'one', 'two'])
    expect(merged.clicks).toEqual([
      {
        enter: [1],
        exit: [],
      },
      {
        enter: [2],
        exit: [],
      },
    ])
  })

  it('turns a node that goes away into an exit', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('title'),
        text('gone', 50),
      ]),
      step(1, 1, [
        text('title'),
      ]),
    ])
    expect(merged.clicks).toEqual([
      {
        enter: [],
        exit: [1],
      },
    ])
  })

  it('replaces a node that changes in place', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('before'),
        text('footer', 500),
      ]),
      step(1, 1, [
        text('after'),
        text('footer', 500),
      ]),
    ])
    // The replacement is painted over what it replaces, and under what the
    // original was under.
    expect(labels(merged)).toEqual(['before', 'after', 'footer'])
    expect(merged.clicks).toEqual([
      {
        enter: [1],
        exit: [0],
      },
    ])
  })

  it('reuses a node that comes back', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('a'),
      ]),
      step(1, 1, []),
      step(1, 2, [
        text('a'),
      ]),
    ])
    expect(labels(merged)).toEqual(['a'])
    expect(merged.clicks).toEqual([
      {
        enter: [],
        exit: [0],
      },
      {
        enter: [0],
        exit: [],
      },
    ])
  })

  it('keeps the paint order of a node inserted in the middle', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('back'),
        text('front', 100),
      ]),
      step(1, 1, [
        text('back'),
        text('middle', 50),
        text('front', 100),
      ]),
    ])
    expect(labels(merged)).toEqual(['back', 'middle', 'front'])
  })

  it('has no click for a step that changes nothing', () => {
    const merged = mergeClickSteps([
      step(1, 0, [
        text('a'),
      ]),
      step(1, 1, [
        text('a'),
      ]),
      step(1, 2, [
        text('a'),
        text('b', 50),
      ]),
    ])
    expect(merged.clicks).toEqual([
      {
        enter: [1],
        exit: [],
      },
    ])
  })

  it('treats a step exported as a picture as one full-slide picture', () => {
    const merged = mergeClickSteps([
      step(1, 0, [], { fallbackPng: PNG }),
      step(1, 1, [], { fallbackPng: `${PNG}#2` }),
    ])
    expect(merged.items.map(item => item.node.rect)).toEqual([
      { x: 0, y: 0, w: 980, h: 552 },
      { x: 0, y: 0, w: 980, h: 552 },
    ])
    expect(merged.clicks).toEqual([
      {
        enter: [1],
        exit: [0],
      },
    ])
  })
})

describe('groupClickSteps', () => {
  it('groups consecutive steps of the same slide', () => {
    const groups = groupClickSteps([
      step(1, 0, []),
      step(2, 0, []),
      step(2, 1, []),
      step(3, 0, []),
    ])
    expect(groups.map(group => group.map(s => `${s.no}/${s.clickIndex}`))).toEqual([
      ['1/0'],
      ['2/0', '2/1'],
      ['3/0'],
    ])
  })
})

describe('timingXml', () => {
  it('starts one effect on the click and the rest with it', () => {
    const xml = timingXml([
      {
        enter: [4, 5],
        exit: [],
      },
    ])
    expect(xml.match(/nodeType="clickEffect"/g)).toHaveLength(1)
    expect(xml.match(/nodeType="withEffect"/g)).toHaveLength(1)
    expect(xml).toContain('<p:spTgt spid="4"/>')
    expect(xml).toContain('<p:spTgt spid="5"/>')
  })

  it('never repeats a time node id', () => {
    const xml = timingXml([
      {
        enter: [4],
        exit: [5],
      },
      {
        enter: [6, 7],
        exit: [],
      },
      {
        enter: [],
        exit: [4],
      },
    ])
    const ids = [
      ...xml.matchAll(/<p:cTn id="(\d+)"/g),
    ].map(match => match[1])
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('removes a replaced shape only once the new one has faded in over it', () => {
    const xml = timingXml([
      {
        enter: [4],
        exit: [5],
      },
    ])
    expect(xml).toContain('presetID="1" presetClass="exit" presetSubtype="0" fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="300"/>')
  })
})

async function build(slides: SlideIr[], animations = true) {
  const buffer = await buildPptx(PptxGenJS, slides, { width: 980, height: 552, animations })
  const zip = await JSZip.loadAsync(buffer)
  const names = Object.keys(zip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))
  const xml = await Promise.all(names.sort().map(name => zip.file(name)!.async('string')))
  return { zip, xml }
}

describe('buildPptx with animations', () => {
  const deck = () => [
    step(1, 0, [
      text('static'),
    ], { note: 'first' }),
    step(2, 0, [
      text('title'),
    ], { note: 'second' }),
    step(2, 1, [
      text('title'),
      text('one', 50),
    ], { note: 'second' }),
    step(2, 2, [
      text('title'),
      text('one', 50),
      text('two', 100),
    ], { note: 'second' }),
  ]

  it('writes one slide per Slidev slide', async () => {
    expect((await build(deck())).xml).toHaveLength(2)
    expect((await build(deck(), false)).xml).toHaveLength(4)
  })

  it('leaves a slide without clicks untouched', async () => {
    const { xml } = await build(deck())
    expect(xml[0]).not.toContain('<p:timing>')
  })

  it('targets the shapes that were actually written', async () => {
    const { xml } = await build(deck())
    const slide = xml[1]
    const idOf = (label: string) => {
      const shape = slide.split('<p:sp>').find(part => part.includes(`<a:t>${label}</a:t>`))!
      return /<p:cNvPr id="(\d+)"/.exec(shape)![1]
    }
    const targets = [
      ...slide.matchAll(/<p:spTgt spid="(\d+)"\/>/g),
    ].map(match => match[1])
    // Each fade is a visibility switch and an effect, both on the same shape.
    expect(targets).toEqual([
      idOf('one'),
      idOf('one'),
      idOf('two'),
      idOf('two'),
    ])
    expect(slide.match(/nodeType="clickEffect"/g)).toHaveLength(2)
    expect(slide).not.toContain(`spid="${idOf('title')}"`)
  })

  it('puts the timing where the schema wants it, in well-formed XML', async () => {
    const { xml } = await build(deck())
    expect(xml[1]).toMatch(/<\/p:clrMapOvr><p:timing>.*<\/p:timing><\/p:sld>$/s)
    const open = xml[1].match(/<p:par>/g)!.length
    expect(xml[1].match(/<\/p:par>/g)).toHaveLength(open)
  })

  it('animates every shape of a box drawn as several', async () => {
    const box: IrNode = {
      kind: 'box',
      sourceId: 9,
      rect: { x: 0, y: 0, w: 100, h: 100 },
      fill: BLACK,
      borders: [
        { width: 2, color: BLACK, style: 'solid' },
        undefined,
        undefined,
        undefined,
      ],
    }
    const { xml } = await build([
      step(1, 0, [
        text('title'),
      ]),
      step(1, 1, [
        text('title'),
        box,
      ]),
    ])
    const targets = new Set([
      ...xml[0].matchAll(/<p:spTgt spid="(\d+)"\/>/g),
    ].map(match => match[1]))
    expect(targets.size).toBe(2)
    expect(xml[0].match(/nodeType="clickEffect"/g)).toHaveLength(1)
  })

  it('stacks picture steps on one slide', async () => {
    const { xml, zip } = await build([
      step(1, 0, [], { fallbackPng: PNG }),
      step(1, 1, [], {
        fallbackPng: PNG.replace('AAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'AAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
      }),
    ])
    expect(xml).toHaveLength(1)
    expect(xml[0].match(/<p:pic>/g)).toHaveLength(2)
    expect(xml[0]).toContain('presetClass="entr"')
    expect(xml[0]).toContain('presetClass="exit"')
    // The alt text must not be the picture's own data URI.
    expect(xml[0]).not.toContain('descr="data:')
    expect(Object.keys(zip.files).filter(name => /^ppt\/media\/.+/.test(name))).toHaveLength(2)
  })
})
