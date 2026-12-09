import { applyMatrix, IDENTITY_MATRIX, type AffineMatrix } from './matrix'

export interface SvgPathCommand {
  command: string
  values: number[]
}

export interface DrawingMlPathGeometry {
  xml: string
  bounds: { x: number; y: number; width: number; height: number }
}

export interface DrawingMlPathOptions {
  emuPerUnit?: number
  transform?: AffineMatrix
}

const ARGUMENT_COUNTS: Readonly<Record<string, number>> = {
  M: 2, m: 2, L: 2, l: 2, H: 1, h: 1, V: 1, v: 1,
  C: 6, c: 6, S: 4, s: 4, Q: 4, q: 4, T: 2, t: 2,
  A: 7, a: 7, Z: 0, z: 0
}
const NUMBER_PATTERN = /[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?/iyu
const SEPARATOR_PATTERN = /[\s,]*/yu
const MAX_PATH_COMMANDS = 200_000

export class SvgPathSyntaxError extends Error {}

export function parseSvgPath(value: string): SvgPathCommand[] {
  const commands: SvgPathCommand[] = []
  let cursor = 0
  let command: string | undefined
  let values: number[] = []
  let needsCoordinates = false

  const append = (name: string, coordinates: number[]) => {
    commands.push({ command: name, values: coordinates })
    if (commands.length > MAX_PATH_COMMANDS) throw new Error('SVG path exceeds the command budget')
  }
  while (cursor < value.length) {
    SEPARATOR_PATTERN.lastIndex = cursor
    SEPARATOR_PATTERN.exec(value)
    cursor = SEPARATOR_PATTERN.lastIndex
    if (cursor >= value.length) break
    const token = value[cursor]!
    if (Object.hasOwn(ARGUMENT_COUNTS, token)) {
      if (values.length !== 0 || needsCoordinates) {
        throw new SvgPathSyntaxError('SVG path has an invalid coordinate count')
      }
      if (commands.length === 0 && token !== 'M' && token !== 'm') {
        throw new SvgPathSyntaxError('SVG path must begin with a moveto')
      }
      command = token
      needsCoordinates = ARGUMENT_COUNTS[command] !== 0
      cursor += 1
      if (ARGUMENT_COUNTS[command] === 0) {
        append(command, [])
        command = undefined
      }
      continue
    }
    if (!command) throw new SvgPathSyntaxError('SVG path coordinate appears before a command')
    const count = ARGUMENT_COUNTS[command]!
    // Arc flags are single bits, not general numbers. Compact SVG can put
    // both flags and the next coordinate together without separators.
    let number: number
    if ((command === 'A' || command === 'a') && (values.length === 3 || values.length === 4)) {
      if (token !== '0' && token !== '1') throw new SvgPathSyntaxError('SVG arc has an invalid flag')
      number = Number(token)
      cursor += 1
    } else {
      NUMBER_PATTERN.lastIndex = cursor
      const match = NUMBER_PATTERN.exec(value)
      if (!match) throw new SvgPathSyntaxError('SVG path contains unsupported syntax')
      number = Number(match[0])
      cursor = NUMBER_PATTERN.lastIndex
      if (!Number.isFinite(number)) throw new SvgPathSyntaxError('SVG path contains a non-finite number')
    }
    values.push(number)
    if (values.length === count) {
      append(command, values)
      needsCoordinates = false
      values = []
      if (command === 'M') command = 'L'
      if (command === 'm') command = 'l'
    }
  }
  if (values.length !== 0 || needsCoordinates) throw new SvgPathSyntaxError('SVG path has an invalid coordinate count')
  return commands
}

export function normalizeSvgPath(source: readonly SvgPathCommand[]): SvgPathCommand[] {
  const absolute = absolutize(source)
  const result: SvgPathCommand[] = []
  let x = 0
  let y = 0
  let subpathX = 0
  let subpathY = 0
  let cubicControlX = 0
  let cubicControlY = 0
  let quadraticControlX = 0
  let quadraticControlY = 0
  let previous = ''

  for (const item of absolute) {
    const values = item.values
    if (item.command === 'M') {
      x = values[0] ?? 0
      y = values[1] ?? 0
      subpathX = x
      subpathY = y
      result.push(item)
    } else if (item.command === 'L') {
      x = values[0] ?? 0
      y = values[1] ?? 0
      result.push(item)
    } else if (item.command === 'C') {
      cubicControlX = values[2] ?? x
      cubicControlY = values[3] ?? y
      x = values[4] ?? x
      y = values[5] ?? y
      result.push(item)
    } else if (item.command === 'S') {
      const firstX = previous === 'C' || previous === 'S' ? 2 * x - cubicControlX : x
      const firstY = previous === 'C' || previous === 'S' ? 2 * y - cubicControlY : y
      cubicControlX = values[0] ?? x
      cubicControlY = values[1] ?? y
      x = values[2] ?? x
      y = values[3] ?? y
      result.push({
        command: 'C',
        values: [firstX, firstY, cubicControlX, cubicControlY, x, y]
      })
    } else if (item.command === 'Q') {
      quadraticControlX = values[0] ?? x
      quadraticControlY = values[1] ?? y
      const endX = values[2] ?? x
      const endY = values[3] ?? y
      result.push({
        command: 'C',
        values: quadraticToCubic(x, y, quadraticControlX, quadraticControlY, endX, endY)
      })
      x = endX
      y = endY
    } else if (item.command === 'T') {
      quadraticControlX = previous === 'Q' || previous === 'T'
        ? 2 * x - quadraticControlX
        : x
      quadraticControlY = previous === 'Q' || previous === 'T'
        ? 2 * y - quadraticControlY
        : y
      const endX = values[0] ?? x
      const endY = values[1] ?? y
      result.push({
        command: 'C',
        values: quadraticToCubic(x, y, quadraticControlX, quadraticControlY, endX, endY)
      })
      x = endX
      y = endY
    } else if (item.command === 'A') {
      const endX = values[5] ?? x
      const endY = values[6] ?? y
      result.push(...arcToCubics(
        x,
        y,
        Math.abs(values[0] ?? 0),
        Math.abs(values[1] ?? 0),
        values[2] ?? 0,
        (values[3] ?? 0) !== 0,
        (values[4] ?? 0) !== 0,
        endX,
        endY
      ))
      x = endX
      y = endY
    } else if (item.command === 'Z') {
      result.push(item)
      x = subpathX
      y = subpathY
    } else {
      throw new Error(`Unsupported normalized SVG path command: ${item.command}`)
    }
    if (item.command !== 'C' && item.command !== 'S') {
      cubicControlX = x
      cubicControlY = y
    }
    if (item.command !== 'Q' && item.command !== 'T') {
      quadraticControlX = x
      quadraticControlY = y
    }
    previous = item.command
  }
  return result
}

export function pathToDrawingMlGeometry(
  value: string,
  options: DrawingMlPathOptions = {}
): DrawingMlPathGeometry {
  const commands = normalizeSvgPath(parseSvgPath(value))
  if (commands.length === 0) throw new SvgPathSyntaxError('SVG path has no drawable commands')
  const matrix = options.transform ?? IDENTITY_MATRIX
  const transformed = commands.map((item) => ({
    command: item.command,
    values: transformCommand(item, matrix)
  }))
  // Walk command points directly, keeping the geometry's existing control-point
  // bounds without passing a variable-size coordinate array as arguments.
  let x = Infinity
  let y = Infinity
  let right = -Infinity
  let bottom = -Infinity
  for (const command of transformed) {
    for (const [pointX, pointY] of commandPoints(command)) {
      x = Math.min(x, pointX)
      y = Math.min(y, pointY)
      right = Math.max(right, pointX)
      bottom = Math.max(bottom, pointY)
    }
  }
  if (x === Infinity || y === Infinity) {
    throw new SvgPathSyntaxError('SVG path has no finite geometry')
  }
  const emuPerUnit = positiveFinite(options.emuPerUnit ?? 12_700, 'EMU scale')
  const width = Math.max(right - x, 1 / emuPerUnit)
  const height = Math.max(bottom - y, 1 / emuPerUnit)
  if (![x, y, width, height].every(Number.isFinite)) {
    throw new Error('SVG path produced non-finite geometry')
  }
  const widthEmu = toEmu(width, emuPerUnit)
  const heightEmu = toEmu(height, emuPerUnit)
  const body = transformed.map((item) => drawingMlCommand(item, x, y, emuPerUnit)).join('')
  return {
    xml: `<a:path w="${widthEmu}" h="${heightEmu}">${body}</a:path>`,
    bounds: { x, y, width, height }
  }
}

function absolutize(source: readonly SvgPathCommand[]): SvgPathCommand[] {
  const result: SvgPathCommand[] = []
  let x = 0
  let y = 0
  let subpathX = 0
  let subpathY = 0
  for (const item of source) {
    const relative = item.command === item.command.toLocaleLowerCase()
    const command = item.command.toLocaleUpperCase()
    const values = [...item.values]
    const point = (index: number) => {
      if (!relative) return
      values[index] = (values[index] ?? 0) + x
      values[index + 1] = (values[index + 1] ?? 0) + y
    }
    if (command === 'M' || command === 'L' || command === 'T') point(0)
    if (command === 'C') {
      point(0)
      point(2)
      point(4)
    }
    if (command === 'S' || command === 'Q') {
      point(0)
      point(2)
    }
    if (command === 'A' && relative) {
      values[5] = (values[5] ?? 0) + x
      values[6] = (values[6] ?? 0) + y
    }
    if (command === 'H') {
      const next = (values[0] ?? 0) + (relative ? x : 0)
      result.push({ command: 'L', values: [next, y] })
      x = next
      continue
    }
    if (command === 'V') {
      const next = (values[0] ?? 0) + (relative ? y : 0)
      result.push({ command: 'L', values: [x, next] })
      y = next
      continue
    }
    result.push({ command, values })
    if (command === 'M') {
      x = values[0] ?? x
      y = values[1] ?? y
      subpathX = x
      subpathY = y
    } else if (command === 'L' || command === 'T') {
      x = values[0] ?? x
      y = values[1] ?? y
    } else if (command === 'C') {
      x = values[4] ?? x
      y = values[5] ?? y
    } else if (command === 'S' || command === 'Q') {
      x = values[2] ?? x
      y = values[3] ?? y
    } else if (command === 'A') {
      x = values[5] ?? x
      y = values[6] ?? y
    } else if (command === 'Z') {
      x = subpathX
      y = subpathY
    }
  }
  return result
}

function quadraticToCubic(
  x0: number,
  y0: number,
  controlX: number,
  controlY: number,
  x3: number,
  y3: number
): number[] {
  return [
    x0 + (2 / 3) * (controlX - x0),
    y0 + (2 / 3) * (controlY - y0),
    x3 + (2 / 3) * (controlX - x3),
    y3 + (2 / 3) * (controlY - y3),
    x3,
    y3
  ]
}

function arcToCubics(
  x1: number,
  y1: number,
  sourceRx: number,
  sourceRy: number,
  angle: number,
  largeArc: boolean,
  sweep: boolean,
  x2: number,
  y2: number
): SvgPathCommand[] {
  if (x1 === x2 && y1 === y2) return []
  if (sourceRx === 0 || sourceRy === 0) {
    return [{ command: 'L', values: [x2, y2] }]
  }
  const phi = (angle * Math.PI) / 180
  const cosPhi = Math.cos(phi)
  const sinPhi = Math.sin(phi)
  const dx = (x1 - x2) / 2
  const dy = (y1 - y2) / 2
  const x1Prime = cosPhi * dx + sinPhi * dy
  const y1Prime = -sinPhi * dx + cosPhi * dy
  let rx = sourceRx
  let ry = sourceRy
  let u = x1Prime / rx
  let v = y1Prime / ry
  let distance = Math.hypot(u, v)
  if (!(distance > 0) || !Number.isFinite(distance)) {
    throw new SvgPathSyntaxError('SVG arc center cannot be normalized')
  }
  if (distance > 1) {
    rx *= distance
    ry *= distance
    u /= distance
    v /= distance
    distance = 1
  }
  // Solve the endpoint-to-center problem in unit-circle coordinates.
  // The original quartic-distance denominator shrinks with coordinate scale;
  // an absolute cutoff incorrectly changes perfectly ordinary small arcs.
  const sign = largeArc === sweep ? -1 : 1
  const centerDistance = sign * Math.sqrt(Math.max(0, 1 - distance * distance))
  const centerU = centerDistance * (v / distance)
  const centerV = -centerDistance * (u / distance)
  const centerXPrime = rx * centerU
  const centerYPrime = ry * centerV
  const centerX = cosPhi * centerXPrime - sinPhi * centerYPrime + (x1 + x2) / 2
  const centerY = sinPhi * centerXPrime + cosPhi * centerYPrime + (y1 + y2) / 2
  const startU = u - centerU
  const startV = v - centerV
  const endU = -u - centerU
  const endV = -v - centerV
  const start = Math.atan2(startV, startU)
  let delta = Math.atan2(startU * endV - startV * endU, startU * endU + startV * endV)
  if (!sweep && delta > 0) delta -= 2 * Math.PI
  if (sweep && delta < 0) delta += 2 * Math.PI
  if (![rx, ry, centerX, centerY, start, delta].every(Number.isFinite) || delta === 0) {
    throw new SvgPathSyntaxError('SVG arc center or angle cannot be represented')
  }
  const quarterTurns = Math.abs(delta) / (Math.PI / 2)
  // Avoid adding a redundant segment for an exact quadrant that rounded
  // infinitesimally above an integer during dimensionless angle calculation.
  const roundedTurns = Math.round(quarterTurns)
  const segments = Math.max(1, Math.abs(quarterTurns - roundedTurns) <=
    8 * Number.EPSILON * Math.max(1, quarterTurns) ? roundedTurns : Math.ceil(quarterTurns))
  const step = delta / segments
  const alpha = (4 / 3) * Math.tan(step / 4)
  const transform = (x: number, y: number): readonly [number, number] => [
    cosPhi * rx * x - sinPhi * ry * y + centerX,
    sinPhi * rx * x + cosPhi * ry * y + centerY
  ]
  return Array.from({ length: segments }, (_, index) => {
    const first = start + index * step
    const second = first + step
    const c1 = transform(Math.cos(first) - alpha * Math.sin(first),
      Math.sin(first) + alpha * Math.cos(first))
    const c2 = transform(Math.cos(second) + alpha * Math.sin(second),
      Math.sin(second) - alpha * Math.cos(second))
    const end = index === segments - 1
      ? [x2, y2]
      : transform(Math.cos(second), Math.sin(second))
    return { command: 'C', values: [...c1, ...c2, ...end] }
  })
}

function transformCommand(item: SvgPathCommand, matrix: AffineMatrix): number[] {
  const values: number[] = []
  for (let index = 0; index < item.values.length; index += 2) {
    const [x, y] = applyMatrix(matrix, item.values[index] ?? 0, item.values[index + 1] ?? 0)
    values.push(x, y)
  }
  return values
}

function commandPoints(item: SvgPathCommand): Array<readonly [number, number]> {
  const result: Array<readonly [number, number]> = []
  for (let index = 0; index < item.values.length; index += 2) {
    result.push([item.values[index] ?? 0, item.values[index + 1] ?? 0])
  }
  return result
}

function drawingMlCommand(
  item: SvgPathCommand,
  originX: number,
  originY: number,
  emuPerUnit: number
): string {
  const point = (index: number) => `<a:pt x="${toEmu(
    (item.values[index] ?? 0) - originX,
    emuPerUnit
  )}" y="${toEmu((item.values[index + 1] ?? 0) - originY, emuPerUnit)}"/>`
  if (item.command === 'M') return `<a:moveTo>${point(0)}</a:moveTo>`
  if (item.command === 'L') return `<a:lnTo>${point(0)}</a:lnTo>`
  if (item.command === 'C') {
    return `<a:cubicBezTo>${point(0)}${point(2)}${point(4)}</a:cubicBezTo>`
  }
  if (item.command === 'Z') return '<a:close/>'
  throw new Error(`Unsupported DrawingML path command: ${item.command}`)
}

export function toEmu(value: number, emuPerUnit = 12_700): number {
  return Math.round(value * emuPerUnit)
}

function positiveFinite(value: number, label: string): number {
  if (!Number.isFinite(value) || value <= 0) throw new Error(`Invalid ${label}`)
  return value
}
