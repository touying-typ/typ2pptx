import { describe, expect, test } from 'vitest'

import {
  normalizeSvgPath,
  parseSvgPath,
  pathToDrawingMlGeometry
} from '../src/svg/path'

describe('portable SVG path conversion', () => {
  test('parses repeated coordinates and converts every relative command to absolute', () => {
    expect(normalizeSvgPath(parseSvgPath(
      'm 10 20 5 0 h 5 v 5 q 5 10 10 0 t 10 0 s 5 -5 10 0 z'
    ))).toEqual([
      { command: 'M', values: [10, 20] },
      { command: 'L', values: [15, 20] },
      { command: 'L', values: [20, 20] },
      { command: 'L', values: [20, 25] },
      { command: 'C', values: [23.333333333333332, 31.666666666666664,
        26.666666666666668, 31.666666666666664, 30, 25] },
      { command: 'C', values: [33.333333333333336, 18.333333333333336,
        36.666666666666664, 18.333333333333336, 40, 25] },
      { command: 'C', values: [40, 25, 45, 20, 50, 25] },
      { command: 'Z', values: [] }
    ])
  })

  test('normalizes elliptical arcs to cubic DrawingML paths', () => {
    const geometry = pathToDrawingMlGeometry('M 10 20 A 30 15 30 0 1 80 50 Z', {
      emuPerUnit: 12_700
    })

    expect(geometry.bounds.width).toBeGreaterThan(65)
    expect(geometry.bounds.height).toBeGreaterThan(25)
    expect(geometry.xml).toContain('<a:cubicBezTo>')
    expect(geometry.xml).toContain('<a:close/>')
    expect(geometry.xml).not.toContain('NaN')
  })

  test('parses compact arc flags and repeated arc coordinates contextually', () => {
    const compact = 'M0 0 A10 10 0 01 10 10 5 5 0 1015 15 a4 4 0 01-4-4'
    expect(parseSvgPath(compact)).toEqual([
      { command: 'M', values: [0, 0] },
      { command: 'A', values: [10, 10, 0, 0, 1, 10, 10] },
      { command: 'A', values: [5, 5, 0, 1, 0, 15, 15] },
      { command: 'a', values: [4, 4, 0, 0, 1, -4, -4] }
    ])
    expect(pathToDrawingMlGeometry(compact)).toEqual(pathToDrawingMlGeometry(
      'M0 0 A10 10 0 0 1 10 10 5 5 0 1 0 15 15 a4 4 0 0 1 -4 -4'
    ))
    expect(() => parseSvgPath('M0 0 A10 10 0 2 1 10 10')).toThrow('invalid flag')
  })

  test('normalizes arcs independently of finite coordinate scale and preserves endpoints', () => {
    const compact = 'M0.002 0 A0.002 0.002 0 0 1 0 0.002'
    const normalized = normalizeSvgPath(parseSvgPath(compact))
    expect(normalized.at(-1)?.values.slice(-2)).toEqual([0, 0.002])
    const scaled = pathToDrawingMlGeometry(compact, { transform: [5000, 0, 0, 5000, 0, 0] })
    const ordinary = pathToDrawingMlGeometry('M10 0 A10 10 0 0 1 0 10')
    expect(scaled.xml).toBe(ordinary.xml)
    expect(scaled.bounds.x).toBeCloseTo(ordinary.bounds.x, 10)
    expect(scaled.bounds.y).toBeCloseTo(ordinary.bounds.y, 10)
    expect(scaled.bounds.width).toBeCloseTo(ordinary.bounds.width, 10)
    expect(scaled.bounds.height).toBeCloseTo(ordinary.bounds.height, 10)

    const compactEllipse = 'M0.002 0.001 A0.003 0.002 30 1 0 0.004 0.003'
    const normalizedEllipse = normalizeSvgPath(parseSvgPath(compactEllipse))
    expect(normalizedEllipse.at(-1)?.values.slice(-2)).toEqual([0.004, 0.003])
    const scaledEllipse = pathToDrawingMlGeometry(compactEllipse, {
      transform: [5000, 0, 0, 5000, 0, 0]
    })
    const ordinaryEllipse = pathToDrawingMlGeometry('M10 5 A15 10 30 1 0 20 15')
    expect(scaledEllipse.xml).toBe(ordinaryEllipse.xml)
    expect(scaledEllipse.bounds.width).toBeCloseTo(ordinaryEllipse.bounds.width, 10)
    expect(scaledEllipse.bounds.height).toBeCloseTo(ordinaryEllipse.bounds.height, 10)
  })

  test('accumulates normal line and cubic control-point bounds after transformation', () => {
    const geometry = pathToDrawingMlGeometry('M -4 3 C -9 6 8 -5 12 1 L 1 8 Z', {
      emuPerUnit: 100,
      transform: [-2, 0, 0, 3, 10, -1]
    })
    expect(geometry.bounds).toEqual({ x: -14, y: -16, width: 42, height: 39 })
    expect(geometry.xml).toContain('w="4200" h="3900"')
    expect(geometry.xml).toContain('<a:cubicBezTo>')
  })

  test('applies an affine matrix before calculating exact geometry bounds', () => {
    const geometry = pathToDrawingMlGeometry('M 0 0 L 10 0 L 10 20 Z', {
      emuPerUnit: 12_700,
      transform: [0, 2, -3, 0, 100, 50]
    })

    expect(geometry.bounds).toEqual({ x: 40, y: 50, width: 60, height: 20 })
    expect(geometry.xml).toContain('w="762000" h="254000"')
  })
})
