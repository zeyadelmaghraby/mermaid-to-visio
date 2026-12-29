// Inline formatting inside YAML strings: **bold**, *italic*, [text](url) and a few tags.
// Every marker is a state toggle, so what the writer emits always parses back to the same runs.
export interface Style { b?: true; i?: true; u?: true; s?: true; sup?: true; sub?: true; color?: string; mark?: string }
export interface Run extends Style { text: string; link?: string }

const TAG = /^<(?:(\/?)(u|s|sup|sub)|color=#?([0-9A-Fa-f]{6})|mark=([A-Za-z]+)|\/(color|mark))>/
const FLAGS = ['u', 's', 'sup', 'sub'] as const
const KEYS = ['b', 'i', ...FLAGS, 'color', 'mark'] as const
const isSpace = (value: string | undefined) => value === undefined || value === '' || /\s/.test(value)

export function sameStyle(left: Run, right: Run) {
  return left.link === right.link && KEYS.every((key) => left[key] === right[key])
}
export function mergeRuns(runs: Run[]): Run[] {
  const merged: Run[] = []
  for (const run of runs) {
    const last = merged[merged.length - 1]
    if (!run.text) continue
    if (last && sameStyle(last, run)) last.text += run.text
    else merged.push({ ...run })
  }
  return merged
}
export const plainText = (value: string) => parseInline(value).map((run) => run.text).join('')

function escape(text: string, following: string, inLink: boolean) {
  const all = text + following
  let result = ''
  // A backslash that ends a run is always escaped: a marker may follow it.
  for (let index = 0; index < text.length; index++) {
    const character = text[index], next = all[index + 1]
    const special = character === '*' || (character === '\\' && (index === text.length - 1 || '\\*<[]'.includes(next)))
      || (character === '<' && TAG.test(all.slice(index, index + 40)))
      || (character === ']' && next === '(') || (inLink && (character === '[' || character === ']'))
    result += special ? `\\${character}` : character
  }
  return result
}

function formatGroup(runs: Run[], following: string, inLink: boolean) {
  // Whitespace next to a bold/italic boundary moves outside the markers.
  const pieces = runs.flatMap((run) => (run.text.match(/\s+|\S+/g) ?? []).map((text) => ({ ...run, text })))
  pieces.forEach((piece, index) => {
    if (piece.text.trim()) return
    for (const key of ['b', 'i'] as const) if (!(pieces[index - 1]?.[key] && pieces[index + 1]?.[key])) delete piece[key]
  })
  const merged = mergeRuns(pieces)
  let result = '', state: Style = {}
  const move = (to: Style) => {
    result += '*'.repeat((state.b !== to.b ? 2 : 0) + (state.i !== to.i ? 1 : 0))
    for (const key of FLAGS) if (state[key] && !to[key]) result += `</${key}>`
    for (const key of ['color', 'mark'] as const) if (state[key] && state[key] !== to[key]) result += `</${key}>`
    for (const key of FLAGS) if (!state[key] && to[key]) result += `<${key}>`
    for (const key of ['color', 'mark'] as const) if (to[key] && state[key] !== to[key]) result += `<${key}=${to[key]}>`
    state = to
  }
  merged.forEach((run, index) => {
    move(run)
    result += escape(run.text, merged.slice(index + 1).map((next) => next.text).join('') + following, inLink)
  })
  move({})
  return result
}

export function formatInline(source: Run[]): string {
  const runs = mergeRuns(source)
  let result = ''
  for (let index = 0; index < runs.length;) {
    const link = runs[index].link
    let end = index
    while (end < runs.length && runs[end].link === link) end++
    const following = runs.slice(end).map((run) => run.text).join('')
    const group = runs.slice(index, end)
    result += link === undefined ? formatGroup(group, runs[end]?.link !== undefined ? '[' : following, false)
      : `[${formatGroup(group, ']', true)}](${link.replace(/[\s()\\]/g, (character) => `%${character.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`)})`
    index = end
  }
  return result
}

type Token = { text: string } | { stars: number; before: boolean; after: boolean } | { tag: RegExpExecArray } | { link: string; inner: string }

function tokenize(source: string): Token[] {
  const tokens: Token[] = []
  let text = ''
  const flush = () => { if (text) tokens.push({ text }); text = '' }
  for (let index = 0; index < source.length;) {
    const character = source[index]
    if (character === '\\' && index + 1 < source.length && '\\*<[]'.includes(source[index + 1])) { text += source[index + 1]; index += 2; continue }
    if (character === '*') {
      let end = index
      while (source[end] === '*') end++
      if (end - index > 3) text += source.slice(index, end)
      else { flush(); tokens.push({ stars: end - index, before: isSpace(source[index - 1]), after: isSpace(source[end]) }) }
      index = end
      continue
    }
    const tag = character === '<' ? TAG.exec(source.slice(index, index + 40)) : null
    if (tag) { flush(); tokens.push({ tag }); index += tag[0].length; continue }
    const link = character === '[' ? /^\[((?:\\[^]|[^[\]\\])+)\]\(([^()\s]+)\)/.exec(source.slice(index)) : null
    if (link) { flush(); tokens.push({ link: link[2], inner: link[1] }); index += link[0].length; continue }
    text += character
    index++
  }
  flush()
  return tokens
}

export function parseInline(source: string): Run[] {
  const tokens = tokenize(source)
  // First pass: decide which asterisks are markers; an unmatched one is an ordinary character.
  const bold = new Set<Token>(), italic = new Set<Token>()
  for (const [set, applies] of [[bold, (stars: number) => stars >= 2], [italic, (stars: number) => stars % 2 === 1]] as const) {
    let open: Token | undefined
    for (const token of tokens) {
      if (!('stars' in token) || !applies(token.stars) || (open ? token.before : token.after)) continue
      set.add(token)
      open = open ? undefined : token
    }
    if (open) set.delete(open)
  }
  const runs: Run[] = [], state: Style = {}
  const toggle = (key: 'b' | 'i') => { if (state[key]) delete state[key]; else state[key] = true }
  for (const token of tokens) {
    if ('text' in token) runs.push({ ...state, text: token.text })
    else if ('link' in token) {
      let link = token.link
      try { link = decodeLink(link) } catch { /* keep an address that is not valid percent-encoding */ }
      runs.push(...parseInline(token.inner).map((run) => ({ ...state, ...run, link })))
    } else if ('stars' in token) {
      const isBold = bold.has(token), isItalic = italic.has(token)
      const literal = token.stars - (isBold ? 2 : 0) - (isItalic ? 1 : 0)
      if (literal) runs.push({ ...state, text: '*'.repeat(literal) })
      if (isBold) toggle('b')
      if (isItalic) toggle('i')
    } else {
      const [, close, flag, color, mark, closed] = token.tag
      if (flag) { const key = flag as typeof FLAGS[number]; if (close) delete state[key]; else state[key] = true }
      else if (color) state.color = color.toUpperCase()
      else if (mark) state.mark = mark
      else if (closed) delete state[closed as 'color' | 'mark']
    }
  }
  return mergeRuns(runs)
}
// Only the characters formatInline had to encode are decoded, so %2F and friends survive.
const decodeLink = (link: string) => link.replace(/%(?:28|29|5C)/gi, (code) => decodeURIComponent(code))
