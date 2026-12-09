import type { Element as XmlElement } from '@xmldom/xmldom'

import {
  applyMatrix,
  IDENTITY_MATRIX,
  parseTransformList,
  type AffineMatrix
} from './matrix'

const NAMED_COLORS: Readonly<Record<string, string>> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF',
  yellow: 'FFFF00', cyan: '00FFFF', magenta: 'FF00FF', orange: 'FFA500',
  purple: '800080', pink: 'FFC0CB', brown: 'A52A2A', gray: '808080', grey: '808080',
  silver: 'C0C0C0', gold: 'FFD700', navy: '000080', teal: '008080', maroon: '800000',
  olive: '808000', lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF',
  transparent: 'FFFFFF'
}

export interface SvgStyleContext {
  fill: string
  stroke: string
  strokeWidth: number
  opacity: number
  fillOpacity: number
  strokeOpacity: number
  lineCap: string
  lineJoin: string
  dashArray: string
  dashOffset: number
}

interface ResolvedGradient {
  kind: 'linearGradient' | 'radialGradient'
  stops: XmlElement[]
  units: string
  spread: string
  transform: AffineMatrix
  hasTransform: boolean
  attribute(name: string): string | null
}

export const DEFAULT_SVG_STYLE: SvgStyleContext = {
  fill: '#000000',
  stroke: 'none',
  strokeWidth: 1,
  opacity: 1,
  fillOpacity: 1,
  strokeOpacity: 1,
  lineCap: 'butt',
  lineJoin: 'miter',
  dashArray: 'none',
  dashOffset: 0
}

export function resolveStyle(
  element: XmlElement,
  parent: SvgStyleContext
): SvgStyleContext {
  const inline = parseInlineStyle(element.getAttribute('style'))
  const value = (name: string): string | null => inline.get(name) || element.getAttribute(name) || null
  return {
    fill: value('fill') ?? parent.fill,
    stroke: value('stroke') ?? parent.stroke,
    strokeWidth: finiteNonNegative(value('stroke-width'), parent.strokeWidth),
    opacity: parent.opacity * finiteUnit(value('opacity'), 1),
    fillOpacity: finiteUnit(value('fill-opacity'), parent.fillOpacity),
    strokeOpacity: finiteUnit(value('stroke-opacity'), parent.strokeOpacity),
    lineCap: value('stroke-linecap') ?? parent.lineCap,
    lineJoin: value('stroke-linejoin') ?? parent.lineJoin,
    dashArray: value('stroke-dasharray') ?? parent.dashArray,
    dashOffset: finiteNumber(value('stroke-dashoffset'), parent.dashOffset)
  }
}

export function supportsDrawingMlStyle(
  element: XmlElement,
  style: SvgStyleContext,
  defs: ReadonlyMap<string, XmlElement>
): boolean {
  const inline = parseInlineStyle(element.getAttribute('style'))
  const value = (name: string): string | null => inline.get(name) || element.getAttribute(name) || null
  if (element.getAttribute('class')) return false
  const supportedInline = new Set([
    'fill', 'stroke', 'stroke-width', 'opacity', 'fill-opacity', 'stroke-opacity',
    'stroke-linecap', 'stroke-linejoin', 'stroke-dasharray', 'stroke-dashoffset',
    'display', 'visibility', 'fill-rule', 'clip-rule', 'stroke-miterlimit',
    'vector-effect', 'paint-order', 'mix-blend-mode', 'isolation', 'clip-path', 'mask',
    'filter', 'marker', 'marker-start', 'marker-mid', 'marker-end',
    'x', 'y', 'width', 'height', 'rx', 'ry', 'r', 'cx', 'cy'
  ])
  if ([...inline.keys()].some((name) => !supportedInline.has(name))) return false
  if (!supportedUserLength(value('stroke-width')) ||
    !supportedUserLength(value('stroke-dashoffset'))) return false
  if (!supportedKeyword(value('display'), ['inline'])) return false
  if (!supportedKeyword(value('visibility'), ['visible'])) return false
  if (!supportedKeyword(value('fill-rule'), ['nonzero'])) return false
  if (!supportedKeyword(value('clip-rule'), ['nonzero'])) return false
  const dashArray = parseDashArray(style.dashArray)
  if (dashArray === null) return false
  if (style.stroke !== 'none' && style.strokeWidth > 0 &&
    !dashArray.every((part) => {
      const normalized = Math.round(part / style.strokeWidth * 100_000)
      return Number.isSafeInteger(normalized) && normalized > 0 && normalized <= 2_147_483_647
    })) return false
  // pathLength calibrates SVG distances, including dashes, while native
  // DrawingML dash lengths are relative only to the stroke width.
  if (element.hasAttribute('pathLength') && dashArray.length > 0 &&
    style.stroke !== 'none' && style.strokeWidth > 0) return false
  if (Math.abs(style.dashOffset) >= 1e-10) return false
  if (!['butt', 'round', 'square'].includes(style.lineCap)) return false
  if (!['miter', 'round', 'bevel'].includes(style.lineJoin)) return false
  if (!supportedKeyword(value('stroke-miterlimit'), ['4'])) return false
  // Native line-end presets cannot preserve arbitrary marker geometry,
  // paint/opacity, clipping or context paint. Keep the source SVG intact.
  if (['marker', 'marker-start', 'marker-mid', 'marker-end'].some((name) =>
    !supportedKeyword(value(name), ['none']))) return false
  if (!supportedKeyword(value('vector-effect'), ['none'])) return false
  if (!supportedKeyword(value('paint-order'), ['normal'])) return false
  if (!supportedKeyword(value('mix-blend-mode'), ['normal'])) return false
  if (!supportedKeyword(value('isolation'), ['auto'])) return false
  if (!supportedPaint(style.fill, defs) || !supportedPaint(style.stroke, defs)) return false
  return ['opacity', 'fill-opacity', 'stroke-opacity'].every((name) =>
    supportedOpacity(value(name)))
}

export function drawingMlFill(
  style: SvgStyleContext,
  defs: ReadonlyMap<string, XmlElement>
): string {
  if (style.fill === 'none') return '<a:noFill/>'
  const reference = paintReference(style.fill)
  if (reference) {
    const gradient = defs.get(reference)
    if (gradient && isGradient(gradient)) {
      return drawingMlGradient(gradient, defs, style.opacity * style.fillOpacity)
    }
    return '<a:noFill/>'
  }
  const color = parseColor(style.fill)
  if (!color) return '<a:noFill/>'
  return `<a:solidFill><a:srgbClr val="${color.rgb}">${alphaXml(
    color.alpha * style.opacity * style.fillOpacity
  )}</a:srgbClr></a:solidFill>`
}

export function drawingMlStroke(
  style: SvgStyleContext,
  defs: ReadonlyMap<string, XmlElement>,
  emuPerUnit: number
): string {
  if (style.stroke === 'none' || style.strokeWidth <= 0) return '<a:ln><a:noFill/></a:ln>'
  const reference = paintReference(style.stroke)
  const paint = reference ? defs.get(reference) : undefined
  const fill = paint && isGradient(paint)
    ? drawingMlGradient(paint, defs, style.opacity * style.strokeOpacity)
    : (() => {
        const color = parseColor(style.stroke)
        return color
          ? `<a:solidFill><a:srgbClr val="${color.rgb}">${alphaXml(
              color.alpha * style.opacity * style.strokeOpacity
            )}</a:srgbClr></a:solidFill>`
          : '<a:noFill/>'
      })()
  const cap = style.lineCap === 'round' ? 'rnd' : style.lineCap === 'square' ? 'sq' : 'flat'
  const join = style.lineJoin === 'round'
    ? '<a:round/>'
    : style.lineJoin === 'bevel'
      ? '<a:bevel/>'
      : '<a:miter lim="800000"/>'
  const dash = drawingMlDash(style.dashArray, style.strokeWidth)
  const lineEnds = '<a:headEnd type="none"/><a:tailEnd type="none"/>'
  return `<a:ln w="${Math.max(1, Math.round(style.strokeWidth * emuPerUnit))}" cap="${cap}">` +
    `${fill}${dash}${join}${lineEnds}</a:ln>`
}

function drawingMlDash(value: string, strokeWidth: number): string {
  const dash = parseDashArray(value)
  if (!dash || dash.length === 0) return ''
  const normalized = dash.map((part) => part / strokeWidth)
  if (approximatelyDash(normalized, [4, 4])) return '<a:prstDash val="dash"/>'
  if (approximatelyDash(normalized, [2, 2])) return '<a:prstDash val="sysDot"/>'
  if (approximatelyDash(normalized, [8, 4])) return '<a:prstDash val="lgDash"/>'
  if (approximatelyDash(normalized, [8, 4, 2, 4])) {
    return '<a:prstDash val="lgDashDot"/>'
  }
  const even = dash.length % 2 === 0 ? dash : [...dash, ...dash]
  const entries: string[] = []
  for (let index = 0; index < even.length; index += 2) {
    const length = Math.round(even[index]! / strokeWidth * 100_000)
    const space = Math.round(even[index + 1]! / strokeWidth * 100_000)
    entries.push(`<a:ds d="${length}" sp="${space}"/>`)
  }
  return `<a:custDash>${entries.join('')}</a:custDash>`
}

function parseDashArray(value: string): number[] | null {
  const normalized = value.trim().toLocaleLowerCase()
  if (!normalized || normalized === 'none') return []
  const parts = normalized.split(/[\s,]+/u).filter(Boolean)
  const numbers = parts.map(Number)
  return numbers.length > 0 && numbers.every((part) => Number.isFinite(part) && part > 0)
    ? numbers
    : null
}

function approximatelyDash(actual: readonly number[], expected: readonly number[]): boolean {
  return actual.length === expected.length && actual.every((value, index) =>
    Math.round(value * 100_000) === expected[index]! * 100_000)
}

export function parseColor(value: string): { rgb: string; alpha: number } | null {
  const normalized = value.trim().toLocaleLowerCase()
  if (!normalized || normalized === 'none') return null
  if (normalized === 'transparent') return { rgb: 'FFFFFF', alpha: 0 }
  if (normalized.startsWith('#')) {
    const hex = normalized.slice(1)
    if (/^[0-9a-f]{3}$/u.test(hex)) {
      return { rgb: [...hex].map((part) => part + part).join('').toLocaleUpperCase(), alpha: 1 }
    }
    if (/^[0-9a-f]{4}$/u.test(hex)) {
      return {
        rgb: [...hex.slice(0, 3)].map((part) => part + part).join('').toLocaleUpperCase(),
        alpha: Number.parseInt(hex[3]! + hex[3]!, 16) / 255
      }
    }
    if (/^[0-9a-f]{6}$/u.test(hex)) return { rgb: hex.toLocaleUpperCase(), alpha: 1 }
    if (/^[0-9a-f]{8}$/u.test(hex)) {
      return {
        rgb: hex.slice(0, 6).toLocaleUpperCase(),
        alpha: Number.parseInt(hex.slice(6), 16) / 255
      }
    }
    return null
  }
  const rgb = normalized.match(/^rgba?\((.*)\)$/u)
  if (rgb) {
    const source = rgb[1]!.trim()
    const parts = source.includes(',')
      ? source.split(',').map((part) => part.trim())
      : (() => {
          const [components, alpha, ...extra] = source.split('/')
          return extra.length ? [] : [
            ...components!.trim().split(/\s+/u), ...(alpha === undefined ? [] : [alpha.trim()])
          ]
        })()
    if (parts.length < 3 || parts.length > 4 || !parts.every(isNumericPercentage)) return null
    const channel = (part: string) => Math.max(0, Math.min(255, Math.round(
      part.endsWith('%') ? Number.parseFloat(part) * 255 / 100 : Number.parseFloat(part)
    )))
    const alphaSource = parts[3]
    const alpha = alphaSource === undefined ? 1 : Math.max(0, Math.min(1,
      Number.parseFloat(alphaSource) / (alphaSource.endsWith('%') ? 100 : 1)))
    return {
      rgb: parts.slice(0, 3).map(channel)
        .map((part) => part.toString(16).padStart(2, '0'))
        .join('').toLocaleUpperCase(),
      alpha
    }
  }
  const named = NAMED_COLORS[normalized]
  return named ? { rgb: named, alpha: normalized === 'transparent' ? 0 : 1 } : null
}

function drawingMlGradient(
  element: XmlElement,
  defs: ReadonlyMap<string, XmlElement>,
  opacity: number
): string {
  const gradient = resolveGradient(element, defs)
  if (!gradient || gradient.stops.length === 0) return '<a:noFill/>'
  const stopPaint = (stop: XmlElement) => {
    const color = parseColor(presentationValue(stop, 'stop-color') ?? '#000000')
      ?? { rgb: '000000', alpha: 1 }
    const stopOpacity = finiteUnit(presentationValue(stop, 'stop-opacity'), 1)
    return `<a:srgbClr val="${color.rgb}">${alphaXml(
      color.alpha * opacity * stopOpacity
    )}</a:srgbClr>`
  }
  // One SVG stop is a uniform paint; DrawingML requires two or more
  // gradient stops. Emit the equivalent solid XML rather than invalid markup.
  if (gradient.stops.length === 1) {
    return `<a:solidFill>${stopPaint(gradient.stops[0]!)}</a:solidFill>`
  }
  let previousOffset = 0
  const entries = gradient.stops.map((stop) => {
    const offset = Math.max(previousOffset, gradientOffset(stop.getAttribute('offset')))
    previousOffset = offset
    return `<a:gs pos="${offset}">${stopPaint(stop)}</a:gs>`
  }).join('')
  if (gradient.kind === 'radialGradient') {
    return `<a:gradFill rotWithShape="1"><a:gsLst>${entries}</a:gsLst>` +
      '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/>' +
      '</a:path></a:gradFill>'
  }
  const x1 = coordinate(gradient.attribute('x1'), 0)
  const y1 = coordinate(gradient.attribute('y1'), 0)
  const x2 = coordinate(gradient.attribute('x2'), 1)
  const y2 = coordinate(gradient.attribute('y2'), 0)
  const start = applyMatrix(gradient.transform, x1, y1)
  const end = applyMatrix(gradient.transform, x2, y2)
  const angle = Math.round((
    (Math.atan2(end[1] - start[1], end[0] - start[0]) * 180 / Math.PI + 360) % 360
  ) * 60_000)
  return `<a:gradFill rotWithShape="1"><a:gsLst>${entries}</a:gsLst>` +
    `<a:lin ang="${angle}" scaled="1"/></a:gradFill>`
}

export function presentationValue(element: XmlElement, name: string): string | null {
  return parseInlineStyle(element.getAttribute('style')).get(name) || element.getAttribute(name) || null
}

export function parseInlineStyle(value: string | null): Map<string, string> {
  const result = new Map<string, string>()
  for (const declaration of value?.split(';') ?? []) {
    const separator = declaration.indexOf(':')
    if (separator <= 0) continue
    result.set(
      declaration.slice(0, separator).trim().toLocaleLowerCase(),
      declaration.slice(separator + 1).trim()
    )
  }
  return result
}

function paintReference(value: string): string | null {
  const match = value.trim().match(/^url\(\s*['"]?#([^'"\s)]+)['"]?\s*\)$/u)
  return match?.[1] ?? null
}

function supportedPaint(value: string, defs: ReadonlyMap<string, XmlElement>): boolean {
  if (value === 'none' || parseColor(value)) return true
  const reference = paintReference(value)
  if (!reference) return false
  const gradient = defs.get(reference)
  return Boolean(gradient && isSupportedGradient(gradient, defs))
}

function isSupportedGradient(
  element: XmlElement,
  defs: ReadonlyMap<string, XmlElement>
): boolean {
  const gradient = resolveGradient(element, defs)
  if (!gradient || gradient.stops.length === 0 || gradient.spread !== 'pad') return false
  if (!gradient.stops.every((stop) =>
    parseColor(presentationValue(stop, 'stop-color') ?? '#000000') !== null &&
    supportedOpacity(presentationValue(stop, 'stop-opacity')) &&
    (stop.getAttribute('offset') === null || isNumericPercentage(stop.getAttribute('offset')!.trim()))
  )) return false
  if (gradient.kind === 'radialGradient') {
    return gradient.units === 'objectBoundingBox' &&
      !gradient.hasTransform &&
      !['fx', 'fy', 'fr'].some((name) => gradient.attribute(name)) &&
      ['cx', 'cy', 'r'].every((name) => isDefaultRadialCoordinate(gradient.attribute(name)))
  }
  if (!linearAxis(gradient)) return false
  if (gradient.units === 'objectBoundingBox') return !gradient.hasTransform
  return gradient.units === 'userSpaceOnUse' && isPositiveAxisScale(gradient.transform) &&
    ['x1', 'y1', 'x2', 'y2'].every((name) => {
      const value = gradient.attribute(name)
      return value !== null && !value.includes('%') && isNumericPercentage(value.trim())
    })
}

interface Bounds { x: number; y: number; width: number; height: number }

function linearAxis(gradient: ResolvedGradient): 'x' | 'y' | null {
  const names = ['x1', 'y1', 'x2', 'y2']
  const defaults = [0, 0, 1, 0]
  const coordinates = names.map((name, index) => {
    const value = gradient.attribute(name)
    return value === null ? defaults[index]! :
      isNumericPercentage(value.trim()) ? coordinate(value, 0) : Number.NaN
  })
  const [x1, y1, x2, y2] = coordinates as [number, number, number, number]
  if (!coordinates.every((value) => Number.isFinite(value) && value >= 0 && value <= 1)) return null
  if (y1 === y2 && Math.min(x1, x2) === 0 && Math.max(x1, x2) === 1) return 'x'
  if (x1 === x2 && Math.min(y1, y2) === 0 && Math.max(y1, y2) === 1) return 'y'
  return null
}

/** DrawingML's angle-only linear fill represents full axial spans, not arbitrary endpoints. */
export function supportsGradientGeometry(
  style: SvgStyleContext,
  defs: ReadonlyMap<string, XmlElement>,
  bounds: Bounds,
  matrix: AffineMatrix
): boolean {
  for (const paint of [style.fill, style.stroke]) {
    const reference = paintReference(paint)
    if (!reference) continue
    const target = defs.get(reference)
    const gradient = target ? resolveGradient(target, defs) : null
    if (!gradient) return false
    // Native paths have already had their geometry transformed. Preserve paint
    // only for positive axis transforms; rotation/skew/reflection needs an
    // additional paint-space transform not currently represented.
    if (!(matrix[0] > 0 && matrix[3] > 0 &&
      Math.abs(matrix[1]) < 1e-10 && Math.abs(matrix[2]) < 1e-10)) return false
    if (gradient.kind !== 'linearGradient' || gradient.units === 'objectBoundingBox') continue
    const axis = linearAxis(gradient)
    if (!axis) return false
    const start = applyMatrix(matrix, ...applyMatrix(gradient.transform,
      coordinate(gradient.attribute('x1'), 0), coordinate(gradient.attribute('y1'), 0)))
    const end = applyMatrix(matrix, ...applyMatrix(gradient.transform,
      coordinate(gradient.attribute('x2'), 1), coordinate(gradient.attribute('y2'), 0)))
    const index = axis === 'x' ? 0 : 1
    const minimum = axis === 'x' ? bounds.x : bounds.y
    const extent = axis === 'x' ? bounds.width : bounds.height
    const tolerance = Math.max(1e-8, extent * 1e-8)
    if (Math.abs(Math.min(start[index], end[index]) - minimum) > tolerance ||
      Math.abs(Math.max(start[index], end[index]) - minimum - extent) > tolerance) return false
  }
  return true
}

// The fixed DrawingML path fill represents only the centered default radius.
function isDefaultRadialCoordinate(value: string | null): boolean {
  if (value === null) return true
  const source = value.trim()
  if (!/^[+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?%?$/iu.test(source)) return false
  const number = Number.parseFloat(source)
  return (source.endsWith('%') ? number / 100 : number) === 0.5
}

function resolveGradient(
  element: XmlElement,
  defs: ReadonlyMap<string, XmlElement>
): ResolvedGradient | null {
  if (!isGradient(element)) return null
  const kind = localName(element) as ResolvedGradient['kind']
  const chain: XmlElement[] = []
  const visited = new Set<string>()
  let current: XmlElement | undefined = element
  while (current) {
    if (localName(current) !== kind) return null
    chain.push(current)
    const href = current.getAttribute('href') || current.getAttribute('xlink:href')
    if (!href) break
    if (!href.startsWith('#') || href.length === 1 || visited.has(href)) return null
    visited.add(href)
    current = defs.get(href.slice(1))
    if (!current) return null
  }
  const attribute = (name: string): string | null => {
    for (const candidate of chain) {
      const value = candidate.getAttribute(name)
      if (value) return value
    }
    return null
  }
  const stops = chain
    .map((candidate) => childElements(candidate)
      .filter((child) => localName(child) === 'stop'))
    .find((candidate) => candidate.length > 0) ?? []
  const transformSource = attribute('gradientTransform')
  let transform = IDENTITY_MATRIX
  try {
    transform = parseTransformList(transformSource)
  } catch {
    return null
  }
  return {
    kind,
    stops,
    units: attribute('gradientUnits') ?? 'objectBoundingBox',
    spread: attribute('spreadMethod') ?? 'pad',
    transform,
    hasTransform: Boolean(transformSource),
    attribute
  }
}

function isPositiveAxisScale(matrix: AffineMatrix): boolean {
  const [scaleX, skewY, skewX, scaleY, translateX, translateY] = matrix
  return scaleX > 0 && scaleY > 0 &&
    Math.abs(skewX) < 1e-10 &&
    Math.abs(skewY) < 1e-10 &&
    Math.abs(translateX) < 1e-10 &&
    Math.abs(translateY) < 1e-10
}

function supportedKeyword(value: string | null, allowed: readonly string[]): boolean {
  return value === null || allowed.includes(value.trim().toLocaleLowerCase())
}

export function supportedUserLength(value: string | null): boolean {
  return value === null || (
    /^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?(?:px)?$/iu.test(value.trim()) &&
    Number.isFinite(Number.parseFloat(value))
  )
}

function isNumericPercentage(value: string): boolean {
  return /^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?%?$/iu.test(value) &&
    Number.isFinite(Number.parseFloat(value))
}

function supportedOpacity(value: string | null): boolean {
  if (value === null) return true
  if (!isNumericPercentage(value.trim())) return false
  const number = Number.parseFloat(value)
  const normalized = value.includes('%') ? number / 100 : number
  return normalized >= 0 && normalized <= 1
}

function alphaXml(value: number): string {
  const alpha = Math.max(0, Math.min(1, value))
  return alpha < 0.99999 ? `<a:alpha val="${Math.round(alpha * 100_000)}"/>` : ''
}

function gradientOffset(value: string | null): number {
  if (!value) return 0
  const number = Number.parseFloat(value)
  if (!Number.isFinite(number)) return 0
  return Math.round(Math.max(0, Math.min(1, value.includes('%') ? number / 100 : number)) * 100_000)
}

function coordinate(value: string | null, fallback: number): number {
  if (!value) return fallback
  const number = Number.parseFloat(value)
  if (!Number.isFinite(number)) return fallback
  return value.includes('%') ? number / 100 : number
}

function finiteUnit(value: string | null, fallback: number): number {
  if (value === null) return fallback
  const number = Number.parseFloat(value)
  return Number.isFinite(number)
    ? Math.max(0, Math.min(1, value.trim().endsWith('%') ? number / 100 : number))
    : fallback
}

function finiteNonNegative(value: string | null, fallback: number): number {
  if (value === null) return fallback
  const number = Number.parseFloat(value)
  return Number.isFinite(number) ? Math.max(0, number) : fallback
}

function finiteNumber(value: string | null, fallback: number): number {
  if (value === null) return fallback
  const number = Number.parseFloat(value)
  return Number.isFinite(number) ? number : Number.NaN
}

function isGradient(element: XmlElement): boolean {
  return localName(element) === 'linearGradient' || localName(element) === 'radialGradient'
}

function localName(element: XmlElement): string {
  return element.localName || element.tagName.replace(/^.*:/u, '')
}

function childElements(element: XmlElement): XmlElement[] {
  const result: XmlElement[] = []
  for (let index = 0; index < element.childNodes.length; index += 1) {
    const node = element.childNodes.item(index)
    if (node?.nodeType === 1) result.push(node as XmlElement)
  }
  return result
}
