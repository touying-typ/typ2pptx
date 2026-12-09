import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { describe, expect, test } from 'vitest'

import { convertSvgToDrawingMl } from '../src/svg/converter'
import { createResvgWasmRasterizer } from '../src/svg/resvg-rasterizer'

describe('portable SVG to DrawingML conversion', () => {
  test('inherits supported paint and opacity from the SVG root', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" fill="#123456" opacity="0.5">
        <path d="M0 0 L10 0 L10 10 Z"/>
      </svg>
    `)

    expect(result.drawingMl).toContain('123456')
    expect(result.drawingMl).toContain('<a:alpha val="50000"/>')
  })

  test('turns native geometry and glyph uses into editable DrawingML in source order', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg"
           xmlns:xlink="http://www.w3.org/1999/xlink"
           viewBox="0 0 100 60">
        <defs>
          <symbol id="glyph"><path d="M0 0 L6 0 L6 8 L0 8 Z"/></symbol>
          <linearGradient id="shade" x1="0" y1="0" x2="1" y2="0">
            <stop offset="0" stop-color="#ff0000"/>
            <stop offset="1" stop-color="#0000ff" stop-opacity="0.5"/>
          </linearGradient>
        </defs>
        <rect x="2" y="3" width="20" height="10" rx="2" fill="url(#shade)"/>
        <g transform="translate(30 20) scale(2 -2)" opacity="0.75">
          <use xlink:href="#glyph" x="4" y="5" fill="#123456"/>
        </g>
        <circle cx="80" cy="20" r="8" fill="none" stroke="#00aa00" stroke-width="2"/>
      </svg>
    `, { emuPerUnit: 12_700 })

    expect(result.nativeShapeCount).toBe(3)
    expect(result.unsupportedElementCount).toBe(0)
    expect(result.drawingMl).toContain('<a:gradFill')
    expect(result.drawingMl).toContain('<a:alpha val="50000"/>')
    expect(result.drawingMl).toContain('<a:alpha val="75000"/>')
    expect(result.drawingMl).toContain('<a:prstGeom prst="ellipse"')
    expect(result.drawingMl).toContain('123456')
    expect(result.drawingMl.indexOf('SVG rectangle')).toBeLessThan(
      result.drawingMl.indexOf('SVG path')
    )
    expect(result.residualHasVisualContent).toBe(false)
  })

  test('resolves the referenced user-space gradient shape emitted by Typst', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">
        <g transform="translate(50 106.85)">
          <path fill="url(#paint)" d="M 0 0v 100h 200v -100Z "/>
        </g>
        <defs>
          <linearGradient id="stops" spreadMethod="pad" gradientUnits="userSpaceOnUse"
            x1="0" y1="0" x2="1" y2="0">
            <stop offset="0%" stop-color="#1a237e"/>
            <stop offset="100%" stop-color="#4fc3f7"/>
          </linearGradient>
        </defs>
        <defs>
          <linearGradient id="paint" gradientTransform="scale(200 100)"
            href="#stops" xlink:href="#stops"/>
        </defs>
      </svg>
    `)

    expect(result.nativeShapeCount).toBe(1)
    expect(result.unsupportedElementCount).toBe(0)
    expect(result.drawingMl).toContain('<a:gradFill')
    expect(result.drawingMl).toContain('1A237E')
    expect(result.drawingMl).toContain('4FC3F7')
    expect(result.residualHasVisualContent).toBe(false)
  })

  test('keeps unsupported clipped or filtered content in a residual SVG fallback', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <defs><clipPath id="clip"><rect width="10" height="10"/></clipPath></defs>
        <g clip-path="url(#clip)"><path d="M0 0 L20 0 L20 20 Z"/></g>
        <path d="M40 0 L50 0 L50 10 Z" filter="url(#shadow)"/>
      </svg>
    `)

    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.residualHasVisualContent).toBe(true)
    expect(result.residualSvg).toContain('clip-path="url(#clip)"')
    expect(result.residualSvg).toContain('filter="url(#shadow)"')
  })

  test('retains filtered artwork instead of replacing clipped shadows or blur', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 72">
      <defs>
        <filter id="shadow"><feDropShadow dx="30" dy="0" stdDeviation="0"
          flood-color="#334455"/></filter>
        <filter id="glow"><feGaussianBlur stdDeviation="3"/></filter>
      </defs>
      <rect x="6" y="6" width="12" height="12" fill="#abcdef" filter="url(#shadow)"/>
      <circle cx="60" cy="20" r="8" fill="#fedcba" filter="url(#glow)"/>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.drawingMl).not.toContain('<a:outerShdw')
    expect(result.residualSvg).toContain('filter="url(#shadow)"')
    expect(result.residualSvg).toContain('filter="url(#glow)"')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 96, height: 72 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    // The default filter region discards the displaced shadow; an explicitly
    // enlarged region renders different artwork.
    expect(await render(result.residualSvg)).not.toBe(await render(svg.replace(
      '<filter id="shadow">', '<filter id="shadow" x="-10%" width="400%">'
    )))
  })

  test('retains SVG line markers with their geometry and marker-child opacity', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
      <defs>
        <marker id="arrow" markerWidth="3" markerHeight="3" viewBox="0 0 10 10"
          refX="10" refY="5" orient="auto">
          <path d="M 0 0 L 10 5 L 0 10 Z" fill="context-stroke"/>
        </marker>
        <marker id="faded" markerWidth="3" markerHeight="3" viewBox="0 0 10 10"
          refX="10" refY="5" orient="auto">
          <path d="M 0 0 L 10 5 L 0 10 Z" fill="context-stroke" opacity="0.25"/>
        </marker>
        <marker id="hidden" markerWidth="3" markerHeight="3" viewBox="0 0 10 10"
          refX="10" refY="5" orient="auto" opacity="0">
          <path d="M 0 0 L 10 5 L 0 10 Z" fill="context-stroke"/>
        </marker>
      </defs>
      <line x1="90" y1="10" x2="10" y2="20" stroke="#123456"
        stroke-width="2" marker-end="url(#arrow)"/>
      <line x1="90" y1="30" x2="10" y2="30" stroke="#123456"
        stroke-width="2" marker-end="url(#faded)"/>
      <line x1="90" y1="40" x2="10" y2="40" stroke="#123456"
        stroke-width="2" marker-end="url(#hidden)"/>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(3)
    expect(result.drawingMl).not.toContain('<a:tailEnd type="triangle"')
    expect(result.residualSvg).toContain('opacity="0.25"')
    expect(result.residualSvg).toContain('opacity="0"')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 100, height: 60 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    expect(await render(result.residualSvg)).not.toBe(await render(svg.replace(
      'opacity="0.25"', 'opacity="1"'
    )))
  })

  test('inherits marker references conservatively while ordinary lines remain editable', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><marker id="arrow"><path d="M0 0 L3 1 L0 2 Z"/></marker></defs>
        <g marker-end="url(#arrow)"><line x2="10" y2="20" stroke="red"/></g>
        <line x2="10" y2="20" stroke="green" marker="url(#arrow)"/>
        <line x2="10" y2="20" stroke="blue" marker-end="none"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(1)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.drawingMl).toContain('<a:srgbClr val="0000FF">')
    expect(result.residualSvg).toContain('marker-end="url(#arrow)"')
    expect(result.residualSvg).toContain('marker="url(#arrow)"')
  })

  test('keeps an unanchored SVG marker in the residual layer', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <defs>
          <marker id="unsafe" markerWidth="3" markerHeight="3">
            <path d="M 0 0 L 10 5 L 0 10 Z"/>
          </marker>
        </defs>
        <line x1="10" y1="10" x2="90" y2="40" stroke="#123456"
          stroke-width="2" marker-end="url(#unsafe)"/>
      </svg>
    `)

    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(1)
    expect(result.residualSvg).toContain('marker-end="url(#unsafe)"')
    expect(result.residualHasVisualContent).toBe(true)
  })

  test('preserves alternating residual and native SVG paint layers', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <path d="M0 0 L20 0 L20 20 Z" fill="#aa0000" filter="url(#shadow)"/>
        <path d="M30 0 L50 0 L50 20 Z" fill="#00aa00"/>
        <path d="M60 0 L80 0 L80 20 Z" fill="#0000aa" clip-path="url(#clip)"/>
      </svg>
    `)

    expect(result.layers.map((layer) => layer.kind)).toEqual([
      'residualSvg', 'drawingMl', 'residualSvg'
    ])
    const residuals = result.layers.filter((layer) => layer.kind === 'residualSvg')
    expect(residuals[0]?.svg).toContain('#aa0000')
    expect(residuals[0]?.svg).not.toContain('#0000aa')
    expect(residuals[1]?.svg).toContain('#0000aa')
    expect(residuals[1]?.svg).not.toContain('#aa0000')
    expect(result.layers[1]).toMatchObject({ kind: 'drawingMl', nativeShapeCount: 1 })
  })

  test('groups converted glyph outlines using compiler-provided formula bounds', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <defs>
          <symbol id="glyph"><path d="M0 0 L6 0 L6 8 L0 8 Z"/></symbol>
        </defs>
        <g transform="translate(10 20)"><use href="#glyph"/></g>
        <g transform="translate(20 20)"><use href="#glyph"/></g>
        <rect x="70" y="10" width="10" height="10"/>
      </svg>
    `, {
      vectorGroups: [{
        id: 'formula-1', kind: 'math', x: 8, y: 18, width: 30, height: 15
      }]
    })

    expect(result.nativeShapeCount).toBe(3)
    expect(result.drawingMl).toContain('<p:grpSp>')
    expect(result.drawingMl).toContain('Typst math formula-1')
    expect(result.drawingMl).toContain('Typst math hit area formula-1')
    expect(result.drawingMl).toContain('<a:alpha val="100"/>')
    expect(result.drawingMl.indexOf('Typst math hit area formula-1')).toBeLessThan(
      result.drawingMl.indexOf('SVG path')
    )
    expect(result.drawingMl.indexOf('<p:grpSp>')).toBeLessThan(
      result.drawingMl.indexOf('SVG rectangle')
    )
    expect(result.residualHasVisualContent).toBe(false)
  })

  test('keeps a referenced symbol intact when only part of it is convertible', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><symbol id="mixed">
          <path d="M0 0 L10 0 L10 10 Z"/>
          <path d="M20 0 L30 0 L30 10 Z" filter="url(#shadow)"/>
        </symbol></defs>
        <use href="#mixed" x="5" y="5"/>
      </svg>
    `)

    expect(result.nativeShapeCount).toBe(0)
    expect(result.residualHasVisualContent).toBe(true)
    expect(result.residualSvg).toContain('<use href="#mixed"')
  })

  test('keeps unsupported paint residual and converts dashed strokes explicitly', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <path d="M0 0 L10 0 L10 10 Z" fill="url(#missing)"/>
        <path d="M20 0 L30 0" fill="none" stroke="#000" stroke-dasharray="2 2"/>
      </svg>
    `)

    expect(result.nativeShapeCount).toBe(1)
    expect(result.unsupportedElementCount).toBe(1)
    expect(result.residualHasVisualContent).toBe(true)
    expect(result.residualSvg).toContain('url(#missing)')
    expect(result.residualSvg).not.toContain('stroke-dasharray="2 2"')
    expect(result.drawingMl).toContain('<a:prstDash val="sysDot"/>')
  })

  test('retains inline clipping and masking, honoring inline style precedence', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <defs>
          <clipPath id="clip"><rect width="10" height="10"/></clipPath>
          <mask id="mask"><rect width="10" height="10" fill="white"/></mask>
        </defs>
        <rect width="30" height="30" clip-path="none" style="clip-path:url(#clip)"/>
        <g style="mask: url(#mask)"><rect width="30" height="30"/></g>
        <rect width="20" height="20" x="40" style="clip-path:none;mask:none"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(1)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.residualSvg).toContain('style="clip-path:url(#clip)"')
    expect(result.residualSvg).toContain('style="mask: url(#mask)"')
  })

  test('applies referenced group transforms, paint and support checks', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <g id="translated" transform="translate(20 30)" fill="red">
            <rect width="10" height="5"/>
          </g>
          <symbol id="symbol" transform="scale(2)" fill="green">
            <rect width="4" height="5"/>
          </symbol>
          <g id="masked" style="mask:url(#mask)"><rect width="10" height="10"/></g>
          <mask id="mask"><rect width="5" height="5" fill="white"/></mask>
        </defs>
        <use href="#translated" x="3" y="4" fill="blue"/>
        <use href="#symbol" x="50" y="0"/>
        <use href="#masked"/>
      </svg>
    `, { emuPerUnit: 100 })
    expect(result.nativeShapeCount).toBe(2)
    expect(result.drawingMl).toContain('<a:off x="2300" y="3400"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="FF0000">')
    expect(result.drawingMl).not.toContain('0000FF')
    expect(result.drawingMl).toContain('<a:ext cx="800" cy="1000"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="008000">')
    expect(result.residualSvg).toContain('<use href="#masked"')
  })

  test('retains symbol viewports rather than misplacing their contents', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><symbol id="glyph" viewBox="0 0 10 10"><rect width="10" height="10"/></symbol></defs>
        <use href="#glyph" width="20" height="30"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.residualSvg).toContain('<use href="#glyph"')
  })

  test('scales strokes and keeps anisotropic or sheared strokes residual', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <g transform="scale(10)">
          <path d="M0 0 L5 0" stroke="red" stroke-width="2" stroke-dasharray="8 8"/>
        </g>
        <rect width="10" height="5" transform="rotate(30) scale(2 -2)" stroke="blue"/>
        <rect width="10" height="5" transform="scale(2 3)" stroke="green"/>
        <rect width="10" height="5" transform="skewX(20)" stroke="gray"/>
        <rect width="10" height="5" transform="scale(2 3)" fill="black"/>
      </svg>
    `, { emuPerUnit: 100 })
    expect(result.nativeShapeCount).toBe(3)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.drawingMl).toContain('<a:ln w="2000"')
    expect(result.drawingMl).toContain('<a:prstDash val="dash"/>')
    expect(result.drawingMl).toContain('<a:ln w="200"')
    expect(result.residualSvg).toContain('stroke="green"')
    expect(result.residualSvg).toContain('stroke="gray"')
  })

  test('restores painted ID targets as non-painted definitions in residual layers', async () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
        <defs><clipPath id="clip"><rect width="10" height="10" x="30" y="0"/></clipPath></defs>
        <rect id="painted" width="20" height="20" fill="red"/>
        <g clip-path="url(#clip)"><use href="#painted" x="30"/></g>
        <rect width="5" height="5" fill="blue"/>
        <g clip-path="url(#clip)"><use href="#painted" x="35"/></g>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(2)
    const residuals = result.layers.filter((layer) => layer.kind === 'residualSvg')
    expect(residuals).toHaveLength(2)
    for (const layer of residuals) {
      expect(layer.svg).toContain('<defs><rect id="painted"')
      expect(layer.svg.match(/id="painted"/gu)).toHaveLength(1)
    }
    const expected = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
      <defs><rect id="painted" width="20" height="20" fill="red"/>
        <clipPath id="clip"><rect width="10" height="10" x="30" y="0"/></clipPath></defs>
      <g clip-path="url(#clip)"><use href="#painted" x="30"/></g>
    </svg>`
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const rendered = (svg: string) => rasterize({ svg, width: 100, height: 60 })
    expect(await rendered(residuals[0]!.svg)).toBe(await rendered(expected))
    expect(await rendered(residuals[0]!.svg)).not.toBe(await rendered(
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60"/>'
    ))
  })

  test('preserves referenced container contents across distinct paint layers', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <g id="parent" fill="red">
          <rect id="child" width="10" height="10"/>
          <circle r="5"/>
        </g>
        <rect width="10" height="10" fill="blue"/>
        <use href="#parent" x="20" style="clip-path:url(#clip)"/>
        <defs><clipPath id="clip"><rect width="100" height="100"/></clipPath></defs>
      </svg>
    `)
    const residuals = result.layers.filter((layer) => layer.kind === 'residualSvg')
    expect(residuals).toHaveLength(2)
    expect(residuals[1]!.svg).toContain('<defs><g id="parent"')
    expect(residuals[1]!.svg).toContain('<rect id="child"')
    expect(residuals[1]!.svg).toContain('<circle r="5"')
  })

  test('normalizes percent opacity for native fills, strokes and gradient stops', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><linearGradient id="fade">
          <stop offset="0%" stop-color="red" stop-opacity="20%"/>
          <stop offset="100%" stop-color="blue" style="stop-opacity:75%"/>
        </linearGradient></defs>
        <rect width="20" height="20" fill="green" opacity="50%" fill-opacity="40%"/>
        <rect width="20" height="20" fill="none" opacity="50%" stroke="black" stroke-opacity="25%"/>
        <rect width="20" height="20" fill="green" opacity="50%" stroke="black"/>
        <rect x="25" width="20" height="20" fill="url(#fade)"/>
        <g fill-opacity="30%"><rect x="50" width="20" height="20" fill="red"
          fill-opacity="70%"/></g>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(4)
    expect(result.unsupportedElementCount).toBe(1)
    expect(result.residualSvg).toContain('fill="green" opacity="50%" stroke="black"')
    expect(result.drawingMl).toContain('<a:alpha val="20000"/>')
    expect(result.drawingMl).toContain('<a:alpha val="12500"/>')
    expect(result.drawingMl).toContain('<a:alpha val="75000"/>')
    expect(result.drawingMl).toContain('<a:alpha val="70000"/>')
    expect(result.drawingMl).toMatch(/<a:srgbClr val="FF0000"><a:alpha val="20000"\/>/u)
  })

  test('does not reorder interleaved shapes to make a vector group', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><symbol id="glyph"><rect width="20" height="20"/></symbol></defs>
        <use href="#glyph" fill="red"/>
        <rect width="20" height="20" fill="blue"/>
        <use href="#glyph" fill="green"/>
      </svg>
    `, { vectorGroups: [{ id: 'formula', kind: 'math', x: 0, y: 0, width: 20, height: 20 }] })
    expect(result.nativeShapeCount).toBe(3)
    expect(result.drawingMl).not.toContain('<p:grpSp>')
    const colors = [...result.drawingMl.matchAll(/<a:srgbClr val="([0-9A-F]+)"/gu)]
      .map((match) => match[1])
    expect(colors).toEqual(['FF0000', '0000FF', '008000'])
  })

  test('preserves ordinary nested SVG viewports instead of flattening them', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 80">
      <svg x="20" y="30" width="20" height="20" viewBox="0 0 10 10">
        <rect width="10" height="10" fill="red"/>
      </svg>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(1)
    expect(result.residualSvg).toContain('viewBox="0 0 10 10"')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 100, height: 80 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    const flattened = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 80">' +
      '<rect width="10" height="10" fill="red"/></svg>'
    expect(await render(result.residualSvg)).not.toBe(await render(flattened))
  })

  test('keeps composited group opacity intact for overlapping leaves and expanded references', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
      <defs><g id="overlaps">
        <rect width="20" height="20" fill="red"/>
        <rect x="10" width="20" height="20" fill="blue"/>
      </g></defs>
      <g opacity="50%">
        <rect width="20" height="20" fill="red"/>
        <rect x="10" width="20" height="20" fill="blue"/>
      </g>
      <g transform="translate(40 0)" opacity="0.5"><use href="#overlaps"/></g>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.residualSvg).toContain('opacity="50%"')
    expect(result.residualSvg).toContain('<use href="#overlaps"')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 100, height: 60 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    const flattened = svg.replace(
      /<g opacity="50%">([\s\S]*?)<\/g>/u,
      (_, children: string) => '<g>' + children.replaceAll(/<rect /gu, '<rect opacity="50%" ') + '</g>'
    )
    expect(await render(result.residualSvg)).not.toBe(await render(flattened))
  })

  test('preserves independent rounded-rectangle radii using native curve geometry', () => {
    const rectangle = (attributes: string) => convertSvgToDrawingMl(
      `<svg xmlns="http://www.w3.org/2000/svg"><rect width="100" height="20" ${attributes}/></svg>`,
      { emuPerUnit: 100 }
    )
    const shallow = rectangle('rx="1"')
    const capsule = rectangle('rx="10"')
    const elliptical = rectangle('rx="10" ry="3" transform="rotate(15)"')
    for (const result of [shallow, capsule, elliptical]) {
      expect(result.nativeShapeCount).toBe(1)
      expect(result.drawingMl).toContain('<a:custGeom>')
      expect(result.drawingMl.match(/<a:cubicBezTo>/gu)).toHaveLength(4)
      expect(result.residualHasVisualContent).toBe(false)
    }
    expect(shallow.drawingMl).toContain('<a:moveTo><a:pt x="100" y="0"/>')
    expect(capsule.drawingMl).toContain('<a:moveTo><a:pt x="1000" y="0"/>')
    expect(rectangle('rx="25%"').nativeShapeCount).toBe(0)
    expect(rectangle('rx="100" ry="100"').drawingMl).toContain(
      '<a:moveTo><a:pt x="5000" y="0"/>'
    )
    expect(rectangle('rx="0" ry="3"').drawingMl).toContain('<a:prstGeom prst="rect"')
  })

  test('retains nondefault radial-gradient geometry while converting the centered default', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <radialGradient id="default">
            <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
          </radialGradient>
          <radialGradient id="centered" href="#default" cx="50%" cy="0.5" r=".5"/>
          <radialGradient id="offcenter" href="#default" cx="10%" cy="10%" r="20%"/>
          <radialGradient id="small" href="#default" r="20%"/>
          <radialGradient id="focal" href="#default" fx="20%"/>
        </defs>
        <rect width="20" height="20" fill="url(#default)"/>
        <rect x="25" width="20" height="20" fill="url(#centered)"/>
        <rect x="50" width="20" height="20" fill="url(#offcenter)"/>
        <rect x="75" width="20" height="20" fill="url(#small)"/>
        <rect x="100" width="20" height="20" fill="url(#focal)"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(2)
    expect(result.unsupportedElementCount).toBe(3)
    expect(result.drawingMl.match(/<a:gradFill/gu)).toHaveLength(2)
    for (const id of ['offcenter', 'small', 'focal']) {
      expect(result.residualSvg).toContain(`fill="url(#${id})"`)
    }
    expect(result.residualSvg).not.toContain('fill="url(#default)"')
  })

  test('converts compact valid arcs without aborting the presentation', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <path d="M0 0 A10 10 0 01 10 10" fill="none" stroke="red"/>
        <path d="M0 0 A10 10 0 2 1 10 10"/>
        <rect width="10" height="10"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(2)
    expect(result.unsupportedElementCount).toBe(1)
    expect(result.drawingMl).toContain('<a:cubicBezTo>')
    expect(result.residualSvg).toContain('A10 10 0 2 1')
  })

  test('keeps embedded stylesheet artwork and selectors intact as one residual', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60">
      <style>rect { fill: red } #circle { fill: blue }</style>
      <rect width="20" height="20"/>
      <circle id="circle" cx="40" cy="10" r="8"/>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.layers).toHaveLength(1)
    expect(result.residualSvg).toContain('rect { fill: red }')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 100, height: 60 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    expect(await render(result.residualSvg)).not.toBe(await render(svg.replace(/<style>.*<\/style>/u, '')))
  })

  test('retains unresolved shape, use and stroke lengths; native unitless and px lengths work', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100">
        <defs><symbol id="glyph"><rect width="10" height="10"/></symbol></defs>
        <rect width="50%" height="20"/>
        <circle r="1em"/>
        <use href="#glyph" x="25%"/>
        <path d="M0 0 L10 10" fill="none" stroke="blue" stroke-width="2%"/>
        <rect width="10" height="20" style="transform:translate(5px)"/>
        <rect width="10" height="20" style="width:50%;fill:green"/>
        <rect width="10px" height="20" style="width:15px;fill:red"/>
      </svg>
    `, { emuPerUnit: 100 })
    expect(result.nativeShapeCount).toBe(1)
    expect(result.unsupportedElementCount).toBe(6)
    expect(result.drawingMl).toContain('<a:ext cx="1500" cy="2000"/>')
    for (const source of ['width="50%"', 'r="1em"', 'x="25%"', 'stroke-width="2%"',
      'transform:translate(5px)', 'width:50%']) {
      expect(result.residualSvg).toContain(source)
    }
  })

  test('retains non-identity root viewBox mappings and keeps matching page viewports native', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"
        viewBox="10 20 200 100"><rect x="10" y="20" width="20" height="20" fill="red"/></svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.residualSvg).toContain('viewBox="10 20 200 100"')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 200, height: 100 })
    expect(await render(result.residualSvg)).toBe(await render(svg))
    expect(await render(result.residualSvg)).not.toBe(await render(svg.replace('10 20 200 100', '0 0 200 100')))
    const matching = svg.replace('10 20 200 100', '0 0 200 100')
    expect(convertSvgToDrawingMl(matching, { viewport: { width: 200, height: 100 } }).nativeShapeCount).toBe(1)
    expect(convertSvgToDrawingMl(matching, { viewport: { width: 400, height: 200 } }).nativeShapeCount).toBe(0)
    expect(convertSvgToDrawingMl(matching.replace('width="200"', 'width="400"')).nativeShapeCount).toBe(0)
  })

  test('retains linear gradients with unresolved endpoint spans or shape transforms', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <linearGradient id="full">
            <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
          </linearGradient>
          <linearGradient id="short" href="#full" x1="25%" x2="75%"/>
          <linearGradient id="diagonal" href="#full" x2="1" y2="1"/>
          <linearGradient id="reverse" href="#full" x1="1" x2="0"/>
          <linearGradient id="user" href="#full" gradientUnits="userSpaceOnUse"
            gradientTransform="scale(20 10)" x1="0" y1="0" x2="1" y2="0"/>
          <linearGradient id="unresolvedStop" href="#full">
            <stop offset="0" stop-color="currentColor"/>
          </linearGradient>
        </defs>
        <rect width="20" height="10" fill="url(#full)"/>
        <rect width="20" height="10" fill="url(#short)"/>
        <rect width="20" height="10" fill="url(#diagonal)"/>
        <rect width="20" height="10" fill="url(#reverse)"/>
        <rect width="20" height="10" fill="url(#full)" transform="rotate(30)"/>
        <rect width="40" height="10" fill="url(#user)"/>
        <rect width="20" height="10" fill="url(#unresolvedStop)"/>
        <path d="M0 0 C10 -20 30 -20 40 0 Z" fill="url(#full)"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(2)
    expect(result.unsupportedElementCount).toBe(6)
    expect(result.drawingMl).toContain('<a:lin ang="0"')
    expect(result.drawingMl).toContain('<a:lin ang="10800000"')
    for (const id of ['short', 'diagonal', 'user', 'unresolvedStop']) {
      expect(result.residualSvg).toContain(`fill="url(#${id})"`)
    }
    expect(result.residualSvg).toContain('transform="rotate(30)"')
  })

  test('keeps scaled, rotated and anisotropic shadows in SVG instead of approximating effects', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <filter id="shadow"><feDropShadow dx="2" dy="3" stdDeviation="2"/></filter>
          <filter id="anisotropic"><feDropShadow stdDeviation="2 4"/></filter>
        </defs>
        <g transform="scale(10)"><rect width="20" height="10" filter="url(#shadow)"/></g>
        <rect width="20" height="10" filter="url(#shadow)" transform="rotate(30)"/>
        <rect width="20" height="10" filter="url(#anisotropic)"/>
        <rect width="20" height="10" filter="url(#shadow)" opacity="0.5"/>
        <rect width="20" height="10" filter="url(#shadow)" transform="translate(30 0)"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(5)
    expect(result.drawingMl).not.toContain('<a:outerShdw')
    expect(result.residualSvg).toContain('transform="scale(10)"')
    expect(result.residualSvg).toContain('transform="rotate(30)"')
    expect(result.residualSvg).toContain('filter="url(#anisotropic)"')
  })

  test('normalizes RGB channel percentages independently of alpha', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <rect width="20" height="10" fill="rgb(100 50 0 / 50%)"/>
        <rect width="20" height="10" fill="rgba(100%,50%,0%,0.25)"/>
        <rect width="20" height="10" fill="rgb(100% 50 0 / 20%)"/>
        <rect width="20" height="10" fill="#1238"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(4)
    expect(result.drawingMl).toContain('<a:srgbClr val="643200"><a:alpha val="50000"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="FF8000"><a:alpha val="25000"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="FF3200"><a:alpha val="20000"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="112233"><a:alpha val="53333"/>')
  })

  test('emits valid solid fill and stroke XML for one-stop SVG gradients', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <linearGradient id="one">
            <stop offset="50%" style="stop-color:#12345680;stop-opacity:50%"/>
          </linearGradient>
          <radialGradient id="radial">
            <stop offset="80%" stop-color="#abcdef" stop-opacity="40%"/>
          </radialGradient>
        </defs>
        <rect width="20" height="20" fill="url(#one)" fill-opacity="0.5"/>
        <rect width="20" height="20" fill="url(#radial)"/>
        <path d="M0 0 L10 10" fill="none" stroke="url(#one)"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(3)
    expect(result.drawingMl).not.toContain('<a:gsLst>')
    expect(result.drawingMl).toContain('<a:solidFill><a:srgbClr val="123456"><a:alpha val="12549"/>')
    expect(result.drawingMl).toContain('<a:solidFill><a:srgbClr val="ABCDEF"><a:alpha val="40000"/>')
    expect(result.drawingMl).toMatch(/<a:ln w="[^"]+"[^>]*><a:solidFill><a:srgbClr val="123456"><a:alpha val="25098"\/>/u)
  })

  test('preserves inline shadow paint, zero alpha and filter region without substitution', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs>
          <filter id="none">
            <feDropShadow dx="3" dy="4" stdDeviation="2"
              flood-opacity="0.6" style="flood-color:red;flood-opacity:0"/>
          </filter>
          <filter id="colored">
            <feDropShadow dx="3" dy="4" stdDeviation="2" flood-color="blue"
              style="flood-color:#ff000080;flood-opacity:50%"/>
          </filter>
          <filter id="default"><feDropShadow/></filter>
          <filter id="unhandled"><feDropShadow style="flood-color:red;display:none"/></filter>
        </defs>
        <rect width="10" height="10" filter="url(#none)"/>
        <rect x="20" width="10" height="10" filter="url(#colored)"/>
        <rect x="40" width="10" height="10" filter="url(#default)"/>
        <rect x="60" width="10" height="10" filter="url(#unhandled)"/>
      </svg>
    `, { emuPerUnit: 100 })
    expect(result.nativeShapeCount).toBe(0)
    expect(result.unsupportedElementCount).toBe(4)
    expect(result.drawingMl).not.toContain('<a:outerShdw')
    expect(result.residualSvg).toContain('style="flood-color:red;flood-opacity:0"')
    expect(result.residualSvg).toContain('style="flood-color:#ff000080;flood-opacity:50%"')
    expect(result.residualSvg).toContain('filter="url(#none)"')
    expect(result.residualSvg).toContain('filter="url(#default)"')
    expect(result.residualSvg).toContain('filter="url(#unhandled)"')
  })

  test('retains pathLength-calibrated dashes while converting unaffected geometry', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <path d="M0 0 L100 0" pathLength="10" fill="none" stroke="red"
          stroke-width="1" stroke-dasharray="1 1"/>
        <g stroke="blue" stroke-dasharray="2 2">
          <path d="M0 10 L100 10" pathLength="10" fill="none"/>
        </g>
        <path d="M0 20 L100 20" pathLength="10" fill="none" stroke="black"/>
        <path d="M0 30 L100 30" fill="none" stroke="green" stroke-dasharray="1 1"/>
      </svg>
    `)
    expect(result.nativeShapeCount).toBe(2)
    expect(result.unsupportedElementCount).toBe(2)
    expect(result.residualSvg.match(/pathLength="10"/gu)).toHaveLength(2)
    expect(result.drawingMl.match(/<a:custDash>/gu)).toHaveLength(1)
  })

  test('uses actual positive stroke width for dash ratios after uniform scaling', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <g transform="scale(100)" stroke="red" fill="none" stroke-width="0.0005">
          <path d="M0 0 L0.1 0" stroke-dasharray="0.002 0.002"/>
          <path d="M0 0.1 L0.1 0.1" stroke-dasharray="0.002 0.001"/>
        </g>
      </svg>
    `, { emuPerUnit: 10_000 })
    expect(result.nativeShapeCount).toBe(2)
    expect(result.drawingMl).toContain('<a:ln w="500"')
    expect(result.drawingMl).toContain('<a:prstDash val="dash"/>')
    expect(result.drawingMl).toContain('<a:ds d="400000" sp="200000"/>')
  })

  test('keeps ordinary compiler-produced Typst shapes and dashed lines native', () => {
    // Generated with Typst 0.15.0: typst compile fixtures/typst-shapes.typ fixtures/typst-shapes.svg
    const svg = readFileSync(new URL('./fixtures/typst-shapes.svg', import.meta.url), 'utf8')
    const result = convertSvgToDrawingMl(svg, { viewport: { width: 120, height: 80 } })
    expect(result.nativeShapeCount).toBe(4)
    expect(result.unsupportedElementCount).toBe(0)
    expect(result.residualHasVisualContent).toBe(false)
    expect(result.drawingMl).toContain('<a:srgbClr val="FF4136">')
    expect(result.drawingMl).toContain('<a:srgbClr val="0074D9">')
    expect(result.drawingMl).toContain('<a:ds d="300000" sp="300000"/>')
    expect(result.drawingMl).toContain('<a:srgbClr val="2ECC40">')
    expect(result.drawingMl).toContain('<a:cubicBezTo>')
  })

  test('retains the complete backdrop of blend-dependent SVG artwork', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 72">
      <rect x="6" y="6" width="24" height="24" fill="#00ff00"/>
      <rect x="6" y="6" width="24" height="24" fill="#ff0000" style="mix-blend-mode:multiply"/>
    </svg>`
    const result = convertSvgToDrawingMl(svg)
    expect(result.requiresOriginalBackdrop).toBe(true)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.layers).toHaveLength(1)
    expect(result.residualSvg).toContain('fill="#00ff00"')
    expect(result.residualSvg).toContain('mix-blend-mode:multiply')
    const wasm = readFileSync(createRequire(import.meta.url).resolve('@resvg/resvg-wasm/index_bg.wasm'))
    const rasterize = createResvgWasmRasterizer(wasm)
    const render = (source: string) => rasterize({ svg: source, width: 96, height: 72 })
    const expected = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 72">' +
      '<rect x="6" y="6" width="24" height="24" fill="#000000"/></svg>'
    expect(await render(result.residualSvg)).toBe(await render(svg))
    expect(await render(result.residualSvg)).toBe(await render(expected))
    expect(await render(result.residualSvg)).not.toBe(await render(svg.replace(
      '<rect x="6" y="6" width="24" height="24" fill="#00ff00"/>', ''
    )))
  })

  test('retains SVG filter inputs sampling the original backdrop', () => {
    const result = convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <defs><filter id="background"><feBlend in="SourceGraphic" in2="BackgroundImage"
          mode="multiply"/></filter></defs>
        <rect width="20" height="20" fill="green"/>
        <rect width="10" height="10" fill="red" filter="url(#background)"/>
      </svg>
    `)
    expect(result.requiresOriginalBackdrop).toBe(true)
    expect(result.nativeShapeCount).toBe(0)
    expect(result.layers).toHaveLength(1)
    expect(result.residualSvg).toContain('fill="green"')
  })

  test('rejects XML with parser errors or external use references', () => {
    expect(() => convertSvgToDrawingMl('<svg><path></svg>')).toThrow('invalid SVG')
    expect(() => convertSvgToDrawingMl(`
      <svg xmlns="http://www.w3.org/2000/svg">
        <use href="https://example.com/art.svg#shape"/>
      </svg>
    `)).toThrow('external SVG references')
  })
})
