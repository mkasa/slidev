/**
 * Click steps as PowerPoint animations, rather than as one slide per step.
 *
 * The print route renders every click step of a slide as its own complete
 * picture of that slide, and nothing in the DOM says which element of step 2
 * "is" which element of step 1. So the steps are diffed by content instead: a
 * node that normalizes to the same thing in several steps is drawn once, and
 * its appearing and disappearing become entrance and exit effects on the
 * click that changes it. Anything that changes in place (a highlighted code
 * line, a moved box) is simply two nodes, one leaving as the other arrives.
 *
 * `pptxgenjs` cannot write animations, so the `<p:timing>` element is added
 * to the finished file. Everything here is pure, like `build.ts`.
 */

import type { Buffer } from 'node:buffer'
import type { IrNode, SlideIr } from './ir'

/** Milliseconds. Slidev's own `v-click` is a short opacity transition. */
export const FADE_MS = 300

export interface MergedItem {
  node: IrNode
  /** `visible[t]` is whether the node is on the slide at click step `t`. */
  visible: boolean[]
}

export interface ClickEffects {
  /** Indexes into `MergedSlide.items`. */
  enter: number[]
  exit: number[]
}

export interface MergedSlide {
  /** Paint order, like `SlideIr.nodes`. */
  items: MergedItem[]
  /** One entry per PowerPoint click. A step that changes nothing has no entry. */
  clicks: ClickEffects[]
}

/** A step exported as one picture is, for merging, a slide holding that one picture. */
function nodesOf(step: SlideIr): IrNode[] {
  if (!step.fallbackPng)
    return step.nodes
  return [
    {
      kind: 'raster',
      sourceId: -1,
      rect: {
        x: 0,
        y: 0,
        w: step.size.w,
        h: step.size.h,
      },
      data: step.fallbackPng,
      // Not a CSS reason, and never shown: `build.ts` recognizes the picture
      // by its `sourceId` and gives it no alt text.
      reason: 'canvas',
      isolate: false,
      hideDescendants: false,
    },
  ]
}

/** Longest common subsequence, as index pairs in ascending order. */
function lcs(a: number[], b: number[]): [number, number][] {
  const n = a.length
  const m = b.length
  const width = m + 1
  const table = new Uint32Array((n + 1) * width)
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      table[i * width + j] = a[i] === b[j]
        ? table[(i + 1) * width + j + 1] + 1
        : Math.max(table[(i + 1) * width + j], table[i * width + j + 1])
    }
  }
  const pairs: [number, number][] = []
  let i = 0
  let j = 0
  while (i < n && j < m) {
    if (a[i] === b[j]) {
      pairs.push([i, j])
      i++
      j++
    }
    else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) {
      i++
    }
    else {
      j++
    }
  }
  return pairs
}

/**
 * Merge the click steps of one slide, given in click order.
 *
 * Paint order has to survive the merge, which is why this is a sequence
 * alignment and not a set union: each step is aligned against what has been
 * merged so far, matched nodes are shared, and new nodes are slotted in just
 * below the next node they were painted under.
 */
export function mergeClickSteps(steps: SlideIr[]): MergedSlide {
  const ids = new Map<string, number>()
  const keyOf = (node: IrNode): number => {
    // `sourceId` is an index into one walk of the page, so the same element
    // has a different one in every step.
    const text = JSON.stringify({ ...node, sourceId: 0 })
    let id = ids.get(text)
    if (id === undefined) {
      id = ids.size
      ids.set(text, id)
    }
    return id
  }

  interface Entry extends MergedItem { key: number }
  let merged: Entry[] = []

  steps.forEach((step, t) => {
    const incoming = nodesOf(step).map(node => ({
      node,
      key: keyOf(node),
    }))
    const pairs = lcs(merged.map(e => e.key), incoming.map(e => e.key))

    const next: Entry[] = []
    let i = 0
    let j = 0
    const fresh = (upTo: number) => {
      for (; j < upTo; j++) {
        const visible = Array.from<boolean>({ length: steps.length }).fill(false)
        visible[t] = true
        next.push({ ...incoming[j], visible })
      }
    }
    for (const [mi, sj] of pairs) {
      for (; i < mi; i++)
        next.push(merged[i])
      // After the older nodes of the same gap, so that what arrives is drawn
      // over what it replaces and can fade in on top of it.
      fresh(sj)
      merged[mi].visible[t] = true
      next.push(merged[mi])
      i = mi + 1
      j = sj + 1
    }
    for (; i < merged.length; i++)
      next.push(merged[i])
    fresh(incoming.length)
    merged = next
  })

  const clicks: ClickEffects[] = []
  for (let t = 1; t < steps.length; t++) {
    const click: ClickEffects = { enter: [], exit: [] }
    merged.forEach((item, index) => {
      if (item.visible[t] && !item.visible[t - 1])
        click.enter.push(index)
      else if (!item.visible[t] && item.visible[t - 1])
        click.exit.push(index)
    })
    if (click.enter.length || click.exit.length)
      clicks.push(click)
  }

  return {
    items: merged.map(({ node, visible }) => ({ node, visible })),
    clicks,
  }
}

/** Consecutive steps of the same slide, which is the order the print route renders them in. */
export function groupClickSteps(slides: SlideIr[]): SlideIr[][] {
  const groups: SlideIr[][] = []
  for (const slide of slides) {
    const last = groups.at(-1)
    if (last && last[0].no === slide.no)
      last.push(slide)
    else
      groups.push([slide])
  }
  return groups
}

/** The effects of one click, on shapes named by their `<p:cNvPr id>`. */
export interface ShapeClick {
  enter: number[]
  exit: number[]
}

/**
 * The `<p:timing>` element for a slide: one "on click" group per entry, every
 * effect in a group starting together.
 *
 * A click that only adds or only removes fades. A click that does both is a
 * replacement, and cross-fading two opaque things lets the background show
 * through halfway, so there the new shapes fade in over the old ones, which
 * are removed once they are covered.
 */
export function timingXml(clicks: ShapeClick[]): string {
  let nextId = 3
  const id = () => nextId++

  const target = (spid: number) => `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`
  const setVisibility = (spid: number, value: 'visible' | 'hidden', delay: number) =>
    `<p:set><p:cBhvr><p:cTn id="${id()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>${target(spid)}`
    + `<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${value}"/></p:to></p:set>`
  const fade = (spid: number, direction: 'in' | 'out') =>
    `<p:animEffect transition="${direction}" filter="fade"><p:cBhvr><p:cTn id="${id()}" dur="${FADE_MS}"/>${target(spid)}</p:cBhvr></p:animEffect>`
  // The first effect of a group is the one the click starts; the rest ride along.
  const effect = (first: boolean, preset: number, kind: 'entr' | 'exit', delay: number, body: () => string) =>
    `<p:par><p:cTn id="${id()}" presetID="${preset}" presetClass="${kind}" presetSubtype="0" fill="hold" nodeType="${first
      ? 'clickEffect'
      : 'withEffect'}">`
      + `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${body()}</p:childTnLst></p:cTn></p:par>`

  // Preset 10 is Fade and 1 is Appear/Disappear; PowerPoint shows these names
  // in its animation pane, so the effects stay editable there.
  const groups = clicks.map((click) => {
    const replacing = click.enter.length > 0 && click.exit.length > 0
    const outer = id()
    const inner = id()
    let first = true
    const effects: string[] = []
    for (const spid of click.enter) {
      effects.push(effect(first, 10, 'entr', 0, () => setVisibility(spid, 'visible', 0) + fade(spid, 'in')))
      first = false
    }
    for (const spid of click.exit) {
      effects.push(replacing
        ? effect(first, 1, 'exit', FADE_MS, () => setVisibility(spid, 'hidden', 0))
        : effect(first, 10, 'exit', 0, () => fade(spid, 'out') + setVisibility(spid, 'hidden', FADE_MS - 1)))
      first = false
    }
    return `<p:par><p:cTn id="${outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>`
      + `<p:par><p:cTn id="${inner}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
      + `${effects.join('')}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`
  })

  return '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
    + '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
    + `${groups.join('')}</p:childTnLst></p:cTn>`
    + '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
    + '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
    + '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
}

/** What the builder recorded for one written slide. */
export interface SlideAnimation {
  /** 1-based position in the file, as in `ppt/slides/slide3.xml`. */
  slideNumber: number
  /** Per merged item, the names of the shapes it was drawn as. An item can be several (a box and its edges) or none. */
  shapeNames: string[][]
  clicks: ClickEffects[]
}

const RE_SHAPE = /<p:cNvPr id="(\d+)" name="([^"]*)"/g

/** Add `<p:timing>` to the slides that have click effects. */
export async function injectAnimations(buffer: Buffer, animations: SlideAnimation[]): Promise<Buffer> {
  if (!animations.length)
    return buffer

  const jszip = await import('jszip')
  const JSZip = jszip.default ?? (jszip as unknown as typeof jszip.default)
  const zip = await JSZip.loadAsync(buffer)

  for (const animation of animations) {
    const path = `ppt/slides/slide${animation.slideNumber}.xml`
    const file = zip.file(path)
    if (!file)
      throw new Error(`[slidev] ${path} is missing from the generated pptx`)
    const xml = await file.async('string')

    // The ids are read back rather than predicted: how `pptxgenjs` numbers
    // shapes is its own business, the names are ours.
    const idByName = new Map<string, number>()
    for (const match of xml.matchAll(RE_SHAPE))
      idByName.set(match[2], Number(match[1]))
    const shapes = (items: number[]) => items
      .flatMap(item => animation.shapeNames[item])
      .map(name => idByName.get(name))
      .filter((id): id is number => id !== undefined)

    const clicks = animation.clicks
      .map(click => ({
        enter: shapes(click.enter),
        exit: shapes(click.exit),
      }))
      .filter(click => click.enter.length || click.exit.length)
    if (!clicks.length)
      continue

    const end = xml.lastIndexOf('</p:sld>')
    if (end < 0)
      throw new Error(`[slidev] ${path} is not a slide`)
    // `<p:timing>` comes after `<p:clrMapOvr>` in the schema, and `pptxgenjs`
    // writes nothing after that.
    zip.file(path, xml.slice(0, end) + timingXml(clicks) + xml.slice(end))
  }

  return await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}
