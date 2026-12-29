import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { OpcPackage, parseXml } from '../formats/vsdx/opcPackage';
import { DEFAULT_THEME_COLORS } from './formats/xlsx/builtinFormats';
import {
  buildWorksheetDrawingXml,
  parseWorksheetDrawing,
} from './formats/xlsx/drawingReader';
import { readXlsxBytes } from './formats/xlsx/reader';
import { writeXlsxBytes } from './formats/xlsx/writer';
import {
  buildAxisLayout,
  colWidthUnitsToPx,
  DEFAULT_COL_WIDTH_CHARS,
  DEFAULT_ROW_HEIGHT_PT,
  getColWidthPx,
  getRowHeightPx,
  rowHeightPtToPx,
} from './gridGeometry';
import { cloneWorksheet, createEmptyWorkbook } from './workbookFactory';
import { computeQuadrantDrawingLayout, EMU_PER_PX } from './drawingLayout';
import type { SDrawingShape, SParseWarning, SWorksheet } from '../../types/sheets';

const TEMPLATES_CANDIDATES = [
  resolve(process.cwd(), 'References/excel/templates.xlsx'),
  resolve(process.cwd(), 'references/excel/templates.xlsx'),
];
const TEMPLATES_XLSX_PATH = TEMPLATES_CANDIDATES.find((p) => existsSync(p)) ?? TEMPLATES_CANDIDATES[0];
const hasTemplatesXlsx = existsSync(TEMPLATES_XLSX_PATH);

function buildLayoutHelpers(ws: SWorksheet, zoom = 1) {
  const rowCount = Math.max(ws.rowCount, 100);
  const colCount = Math.max(ws.colCount, 26);
  const rowLayout = buildAxisLayout(rowCount, (r) => getRowHeightPx(ws, r, zoom));
  const colLayout = buildAxisLayout(colCount, (c) => getColWidthPx(ws, c, zoom));
  const defaultRowHeightPx = rowHeightPtToPx(ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, 1);
  const defaultColWidthPx = colWidthUnitsToPx(ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, 1);
  return { rowCount, colCount, rowLayout, colLayout, defaultRowHeightPx, defaultColWidthPx };
}

describe.skipIf(!hasTemplatesXlsx)('Excel DrawingML — templates.xlsx real fixture', () => {
  it('parses all 66 lines on sheet 5A and ignores a14:hiddenFill', async () => {
    const raw = new Uint8Array(readFileSync(TEMPLATES_XLSX_PATH));
    const wb = await readXlsxBytes(raw, 'templates.xlsx');
    const sheet5A = wb.sheets.find((s) => s.name === '5A');
    expect(sheet5A).toBeDefined();
    expect(sheet5A!.drawings).toBeDefined();
    expect(sheet5A!.drawings!.length).toBe(66);
    expect(sheet5A!.drawingPath).toBe('xl/drawings/drawing1.xml');

    for (const shape of sheet5A!.drawings!) {
      expect(shape.preset).toBe('line');
      expect(shape.stroke?.color).toBe('#000000');
      expect(shape.fill?.type).toBe('none');
      expect(shape.anchor.type).toBe('twoCell');
      expect(shape.stroke?.cap).toBe('rnd');
    }
  });

  it('positions all 66 lines inside columns E-F and rows 5..54 with exact bus offsets and zoom scaling', async () => {
    const raw = new Uint8Array(readFileSync(TEMPLATES_XLSX_PATH));
    const wb = await readXlsxBytes(raw, 'templates.xlsx');
    const sheet5A = wb.sheets.find((s) => s.name === '5A')!;

    const z1 = buildLayoutHelpers(sheet5A, 1);
    const layout1 = computeQuadrantDrawingLayout({
      worksheet: sheet5A,
      rowOffsets: z1.rowLayout.offsets,
      colOffsets: z1.colLayout.offsets,
      rowCount: z1.rowCount,
      colCount: z1.colCount,
      defaultRowHeightPx: z1.defaultRowHeightPx,
      defaultColWidthPx: z1.defaultColWidthPx,
      startRow: 0,
      endRow: z1.rowCount - 1,
      startCol: 0,
      endCol: z1.colCount - 1,
      zoom: 1,
      quadrantId: 'main',
    });

    expect(layout1).not.toBeNull();
    expect(layout1!.shapes.length).toBe(66);

    const colELeft = z1.colLayout.offsets[4];
    const colFLeft = z1.colLayout.offsets[5];
    const colFRight = z1.colLayout.offsets[6];
    const row5Top = z1.rowLayout.offsets[5];
    const row55Top = z1.rowLayout.offsets[55];

    let hasInnerRingBus = false;
    let hasOuterTipBus = false;
    let hasProngAtColE = false;

    for (const s of layout1!.shapes) {
      expect(s.element).toBe('line');
      const minX = Math.min(s.x1!, s.x2!);
      const maxX = Math.max(s.x1!, s.x2!);
      const minY = Math.min(s.y1!, s.y2!);
      const maxY = Math.max(s.y1!, s.y2!);

      expect(minX).toBeGreaterThanOrEqual(colELeft - 1);
      expect(maxX).toBeLessThanOrEqual(colFRight + 1);
      expect(minY).toBeGreaterThanOrEqual(row5Top - 1);
      expect(maxY).toBeLessThanOrEqual(row55Top + 1);

      // Vertical inner Ring bus at col E + 41px (snapped to +0.5 for 1px stroke)
      if (Math.abs(s.x1! - s.x2!) < 0.01 && Math.abs(s.x1! - (colELeft + 41.5)) <= 0.6) {
        hasInnerRingBus = true;
      }
      // Vertical outer Tip bus at col F + 19px (snapped to +0.5 for 1px stroke)
      if (Math.abs(s.x1! - s.x2!) < 0.01 && Math.abs(s.x1! - (colFLeft + 19.5)) <= 0.6) {
        hasOuterTipBus = true;
      }
      // Horizontal prongs starting at col E left edge
      if (Math.abs(s.y1! - s.y2!) < 0.01 && Math.abs(minX - colELeft) <= 0.6) {
        hasProngAtColE = true;
      }
    }

    expect(hasInnerRingBus).toBe(true);
    expect(hasOuterTipBus).toBe(true);
    expect(hasProngAtColE).toBe(true);

    // Zoom 1.5 scaling check
    const z15 = buildLayoutHelpers(sheet5A, 1.5);
    const layout15 = computeQuadrantDrawingLayout({
      worksheet: sheet5A,
      rowOffsets: z15.rowLayout.offsets,
      colOffsets: z15.colLayout.offsets,
      rowCount: z15.rowCount,
      colCount: z15.colCount,
      defaultRowHeightPx: z15.defaultRowHeightPx,
      defaultColWidthPx: z15.defaultColWidthPx,
      startRow: 0,
      endRow: z15.rowCount - 1,
      startCol: 0,
      endCol: z15.colCount - 1,
      zoom: 1.5,
      quadrantId: 'main',
    });

    expect(layout15).not.toBeNull();
    expect(layout15!.shapes.length).toBe(66);
    const expectedRing15 = z15.colLayout.offsets[4] + 41 * 1.5;
    const foundRing15 = layout15!.shapes.some(
      (s) => Math.abs(s.x1! - s.x2!) < 0.01 && Math.abs(s.x1! - expectedRing15) <= 1.2,
    );
    expect(foundRing15).toBe(true);
    expect(layout15!.shapes[0].strokeWidth).toBeCloseTo(1.5, 2);
  });

  it('round-trips sheet 5A drawing XML & rels losslessly via writeXlsxBytes', async () => {
    const raw = new Uint8Array(readFileSync(TEMPLATES_XLSX_PATH));
    const wb = await readXlsxBytes(raw, 'templates.xlsx');
    const sheet5A = wb.sheets.find((s) => s.name === '5A')!;
    const origAnchors = sheet5A.drawings!.map((d) => d.anchor);

    const saved = await writeXlsxBytes(wb, 'xlsx');
    const savedPkg = await OpcPackage.fromBytes(saved);

    const sheet4Xml = savedPkg.getText('xl/worksheets/sheet4.xml') ?? '';
    expect(sheet4Xml).toMatch(/<drawing r:id="[^"]+"\/>/);

    const sheet4Rels = savedPkg.getRelationships('xl/worksheets/sheet4.xml');
    const drawRel = sheet4Rels.find((r) => r.type.endsWith('/drawing') && !r.type.endsWith('/vmlDrawing'));
    expect(drawRel).toBeDefined();
    expect(drawRel!.target).toBe('../drawings/drawing1.xml');

    const reparsed = await readXlsxBytes(saved, 'templates-out.xlsx');
    const reparsed5A = reparsed.sheets.find((s) => s.name === '5A')!;
    expect(reparsed5A.drawings?.length).toBe(66);
    expect(reparsed5A.drawings!.map((d) => d.anchor)).toEqual(origAnchors);
  });

  it('allocates distinct drawing parts when duplicating a sheet with drawings', async () => {
    const raw = new Uint8Array(readFileSync(TEMPLATES_XLSX_PATH));
    const wb = await readXlsxBytes(raw, 'templates.xlsx');
    const sheet5A = wb.sheets.find((s) => s.name === '5A')!;
    const copy = cloneWorksheet(sheet5A);
    copy.id = `${sheet5A.id}-copy`;
    copy.name = '5A (2)';
    wb.sheets.push(copy);

    const saved = await writeXlsxBytes(wb, 'xlsx');
    const savedPkg = await OpcPackage.fromBytes(saved);
    expect(savedPkg.hasPart('xl/drawings/drawing1.xml')).toBe(true);
    expect(savedPkg.hasPart('xl/drawings/drawing2.xml')).toBe(true);

    const reparsed = await readXlsxBytes(saved, 'templates-dup.xlsx');
    const origOut = reparsed.sheets.find((s) => s.name === '5A')!;
    const dupOut = reparsed.sheets.find((s) => s.name === '5A (2)')!;
    expect(origOut.drawings?.length).toBe(66);
    expect(dupOut.drawings?.length).toBe(66);
    expect(origOut.drawingPath).not.toBe(dupOut.drawingPath);
  });
});

describe('Excel DrawingML — parser & layout features', () => {
  it('parses oneCellAnchor, absoluteAnchor, cxnSp, grpSp, AlternateContent, schemeClr, style fallback, and txBody', () => {
    const xml = `<?xml version="1.0" encoding="utf-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>47625</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="10" name="Box 1"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr>
        <a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 20000"/></a:avLst></a:prstGeom>
        <a:solidFill><a:schemeClr val="accent1"><a:tint val="50000"/><a:alpha val="80000"/></a:schemeClr></a:solidFill>
        <a:ln w="19050"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:prstDash val="dash"/></a:ln>
      </xdr:spPr>
      <xdr:txBody>
        <a:bodyPr anchor="ctr"/>
        <a:lstStyle/>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Hello</a:t></a:r></a:p>
        <a:p><a:r><a:t>World</a:t></a:r></a:p>
      </xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:oneCellAnchor>

  <xdr:absoluteAnchor>
    <xdr:pos x="190500" y="95250"/>
    <xdr:ext cx="762000" cy="381000"/>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="11" name="Conn 1"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:xfrm flipH="1" flipV="1"><a:off x="0" y="0"/><a:ext cx="762000" cy="381000"/></a:xfrm>
        <a:prstGeom prst="bentConnector3"><a:avLst><a:gd name="adj1" fmla="val 35000"/></a:avLst></a:prstGeom>
        <a:ln w="19050">
          <a:solidFill><a:srgbClr val="CC0000"/></a:solidFill>
          <a:prstDash val="lgDash"/>
          <a:headEnd type="oval" w="sm" len="sm"/>
          <a:tailEnd type="triangle" w="lg" len="lg"/>
        </a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:absoluteAnchor>

  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:grpSp>
      <xdr:nvGrpSpPr><xdr:cNvPr id="20" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
      <xdr:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/>
          <a:chOff x="0" y="0"/><a:chExt cx="1000" cy="1000"/>
        </a:xfrm>
      </xdr:grpSpPr>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="21" name="Child Styled"/><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr>
          <a:xfrm><a:off x="250" y="250"/><a:ext cx="500" cy="500"/></a:xfrm>
          <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
        </xdr:spPr>
        <xdr:style>
          <a:lnRef idx="1"><a:schemeClr val="accent2"><a:shade val="75000"/></a:schemeClr></a:lnRef>
          <a:fillRef idx="1"><a:schemeClr val="accent3"/></a:fillRef>
          <a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef>
        </xdr:style>
      </xdr:sp>
    </xdr:grpSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <mc:AlternateContent>
    <mc:Choice Requires="a14">
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:cxnSp>
          <xdr:nvCxnSpPr><xdr:cNvPr id="30" name="Curved"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
          <xdr:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="curvedConnector3"><a:avLst/></a:prstGeom>
            <a:ln w="9525"><a:solidFill><a:srgbClr val="008800"/></a:solidFill></a:ln>
          </xdr:spPr>
        </xdr:cxnSp>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
    </mc:Choice>
    <mc:Fallback/>
  </mc:AlternateContent>
</xdr:wsDr>`;

    const pkg = OpcPackage.createEmpty();
    pkg.setXml('xl/drawings/drawing1.xml', parseXml(xml));
    const warnings: SParseWarning[] = [];
    const shapes = parseWorksheetDrawing(pkg, 'xl/drawings/drawing1.xml', DEFAULT_THEME_COLORS, warnings);

    expect(shapes.length).toBe(4);

    // 1. oneCellAnchor roundRect with schemeClr + tint + alpha + rotation + txBody
    const box = shapes[0];
    expect(box.anchor.type).toBe('oneCell');
    expect(box.preset).toBe('roundRect');
    expect(box.rotationDeg).toBe(90);
    expect(box.fill?.type).toBe('solid');
    expect(box.fill?.opacity).toBeCloseTo(0.8, 2);
    expect(box.stroke?.color).toBe('#112233');
    expect(box.stroke?.dash).toBe('dash');
    expect(box.text).toBe('Hello\nWorld');
    expect(box.textAlign).toBe('center');
    expect(box.verticalAlign).toBe('middle');
    expect(box.fontSizePt).toBe(12);
    expect(box.fontFamily).toBe('Arial');

    // 2. absoluteAnchor bentConnector3 with flipH/flipV/arrowheads
    const conn = shapes[1];
    expect(conn.kind).toBe('connector');
    expect(conn.anchor.type).toBe('absolute');
    expect(conn.flipH).toBe(true);
    expect(conn.flipV).toBe(true);
    expect(conn.stroke?.headEnd).toEqual({ type: 'oval', width: 'sm', length: 'sm' });
    expect(conn.stroke?.tailEnd).toEqual({ type: 'triangle', width: 'lg', length: 'lg' });

    // 3. Flattened grpSp child with groupSubBox & <xdr:style> fallback
    const child = shapes[2];
    expect(child.preset).toBe('ellipse');
    expect(child.groupSubBox).toEqual({ u0: 0.25, v0: 0.25, u1: 0.75, v1: 0.75 });
    expect(child.stroke?.color).toBeDefined();
    expect(child.fill?.type).toBe('solid');
    expect(child.fill?.color).toBeDefined();

    // 4. mc:AlternateContent unwrapped curvedConnector3
    const curved = shapes[3];
    expect(curved.name).toBe('Curved');
    expect(curved.preset).toBe('curvedConnector3');
    expect(curved.stroke?.color).toBe('#008800');
  });

  it('clamps hidden row/col offsets, filters frozen-pane quadrants, and renders connectors with markers', () => {
    const wb = createEmptyWorkbook('Test');
    const ws = wb.sheets[0];
    ws.frozenRows = 3;
    ws.frozenCols = 3;
    ws.rowMeta[1] = { hidden: true };
    ws.colMeta[1] = { hidden: true };

    const shapes: SDrawingShape[] = [
      {
        id: 'sh-hidden-anchor',
        name: 'InHidden',
        kind: 'connector',
        preset: 'straightConnector1',
        anchor: {
          type: 'twoCell',
          from: { col: 1, colOffEmu: 500000, row: 1, rowOffEmu: 500000 },
          to: { col: 1, colOffEmu: 500000, row: 1, rowOffEmu: 500000 },
        },
        stroke: {
          color: '#0000FF',
          widthEmu: EMU_PER_PX * 2,
          dash: 'dashDot',
          headEnd: { type: 'stealth', width: 'med', length: 'med' },
          tailEnd: { type: 'arrow', width: 'sm', length: 'sm' },
        },
      },
      {
        id: 'sh-main-only',
        name: 'MainOnly',
        kind: 'shape',
        preset: 'diamond',
        anchor: {
          type: 'oneCell',
          from: { col: 5, colOffEmu: 0, row: 5, rowOffEmu: 0 },
          widthEmu: EMU_PER_PX * 80,
          heightEmu: EMU_PER_PX * 40,
        },
        fill: { type: 'solid', color: '#FFEEAA' },
        stroke: { color: '#333333', widthEmu: EMU_PER_PX },
      },
    ];
    ws.drawings = shapes;

    const h = buildLayoutHelpers(ws, 1);

    const topLeft = computeQuadrantDrawingLayout({
      worksheet: ws,
      rowOffsets: h.rowLayout.offsets,
      colOffsets: h.colLayout.offsets,
      rowCount: h.rowCount,
      colCount: h.colCount,
      defaultRowHeightPx: h.defaultRowHeightPx,
      defaultColWidthPx: h.defaultColWidthPx,
      startRow: 0,
      endRow: 2,
      startCol: 0,
      endCol: 2,
      zoom: 1,
      quadrantId: 'topLeft',
    });
    expect(topLeft).not.toBeNull();
    expect(topLeft!.shapes.map((s) => s.id)).toEqual(['sh-hidden-anchor']);
    // Hidden row 1 / col 1 collapse their offset to start of row 1 / col 1
    expect(topLeft!.shapes[0].x1).toBe(h.colLayout.offsets[1]);
    expect(topLeft!.shapes[0].y1).toBe(h.rowLayout.offsets[1]);
    expect(topLeft!.markers.length).toBe(2);
    expect(topLeft!.shapes[0].markerStart).toContain('drw-m-topLeft-');
    expect(topLeft!.shapes[0].markerEnd).toContain('drw-m-topLeft-');
    expect(topLeft!.shapes[0].strokeDasharray).toBeDefined();

    const main = computeQuadrantDrawingLayout({
      worksheet: ws,
      rowOffsets: h.rowLayout.offsets,
      colOffsets: h.colLayout.offsets,
      rowCount: h.rowCount,
      colCount: h.colCount,
      defaultRowHeightPx: h.defaultRowHeightPx,
      defaultColWidthPx: h.defaultColWidthPx,
      startRow: 3,
      endRow: 20,
      startCol: 3,
      endCol: 10,
      zoom: 1,
      quadrantId: 'main',
    });
    expect(main).not.toBeNull();
    expect(main!.shapes.map((s) => s.id)).toEqual(['sh-main-only']);
    expect(main!.shapes[0].element).toBe('path');
  });

  it('round-trips a synthetic workbook (no rawArchiveBytes) with serialized drawings', async () => {
    const wb = createEmptyWorkbook('Synthetic');
    wb.sheets[0].drawings = [
      {
        id: 'shape-1',
        name: 'DiagLine',
        kind: 'connector',
        preset: 'bentConnector3',
        anchor: {
          type: 'twoCell',
          from: { col: 1, colOffEmu: 9525, row: 1, rowOffEmu: 19050 },
          to: { col: 4, colOffEmu: 28575, row: 6, rowOffEmu: 38100 },
        },
        adjustValues: { adj1: 40000 },
        stroke: {
          color: '#2244AA',
          widthEmu: EMU_PER_PX * 2,
          dash: 'dash',
          cap: 'rnd',
          tailEnd: { type: 'triangle', width: 'med', length: 'med' },
        },
      },
      {
        id: 'shape-2',
        name: 'NoteBox',
        kind: 'shape',
        preset: 'rect',
        anchor: {
          type: 'oneCell',
          from: { col: 2, colOffEmu: 0, row: 8, rowOffEmu: 0 },
          widthEmu: EMU_PER_PX * 120,
          heightEmu: EMU_PER_PX * 50,
        },
        fill: { type: 'solid', color: '#E8F4FA' },
        stroke: { color: '#1B6EC2', widthEmu: EMU_PER_PX },
        text: 'Synthetic Note',
        textColor: '#111111',
        fontSizePt: 10,
        textAlign: 'left',
        verticalAlign: 'top',
      },
    ];

    // Also sanity-check serializer directly produces valid XML
    const directXml = buildWorksheetDrawingXml(wb.sheets[0].drawings);
    expect(directXml).toContain('<xdr:wsDr');
    expect(directXml).toContain('bentConnector3');
    expect(directXml).toContain('Synthetic Note');

    const saved = await writeXlsxBytes(wb, 'xlsx');
    const reparsed = await readXlsxBytes(saved, 'synthetic.xlsx');
    expect(reparsed.sheets[0].drawings?.length).toBe(2);
    expect(reparsed.sheets[0].drawings![0].preset).toBe('bentConnector3');
    expect(reparsed.sheets[0].drawings![0].stroke?.color).toBe('#2244AA');
    expect(reparsed.sheets[0].drawings![0].stroke?.tailEnd?.type).toBe('triangle');
    expect(reparsed.sheets[0].drawings![1].text).toBe('Synthetic Note');
    expect(reparsed.sheets[0].drawings![1].fill).toEqual({ type: 'solid', color: '#E8F4FA' });
  });

  it('discovers drawings via .rels only, ignores a14:hiddenFill, preserves round cap, and isolates duplicated sheet drawings', async () => {
    const pkg = OpcPackage.createEmpty();
    pkg.setXml(
      '[Content_Types].xml',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>`),
    );
    pkg.setXml(
      '_rels/.rels',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`),
    );
    pkg.setXml(
      'xl/workbook.xml',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`),
    );
    pkg.setXml(
      'xl/_rels/workbook.xml.rels',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`),
    );
    // Intentionally omit <drawing r:id="..."/> on sheet1.xml to test .rels-only discovery
    pkg.setXml(
      'xl/worksheets/sheet1.xml',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData/>
</worksheet>`),
    );
    pkg.setXml(
      'xl/worksheets/_rels/sheet1.xml.rels',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`),
    );
    pkg.setXml(
      'xl/drawings/drawing1.xml',
      parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="2" name="Line 1"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm>
        <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
        <a:noFill/>
        <a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:round/><a:headEnd/><a:tailEnd/></a:ln>
        <a:extLst>
          <a:ext uri="{HIDDEN}">
            <a14:hiddenFill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a14:hiddenFill>
          </a:ext>
        </a:extLst>
      </xdr:spPr>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`),
    );

    const rawBytes = await pkg.toBytes();
    const wb = await readXlsxBytes(rawBytes, 'rels-only.xlsx');
    expect(wb.sheets.length).toBe(1);
    const orig = wb.sheets[0];
    expect(orig.drawingPath).toBe('xl/drawings/drawing1.xml');
    expect(orig.drawings?.length).toBe(1);
    expect(orig.drawings![0].preset).toBe('line');
    expect(orig.drawings![0].fill?.type).toBe('none');
    expect(orig.drawings![0].stroke?.cap).toBe('rnd');

    const copy = cloneWorksheet(orig);
    copy.id = `${orig.id}-copy`;
    copy.name = 'Sheet1 (2)';
    wb.sheets.push(copy);

    const savedBytes = await writeXlsxBytes(wb, 'xlsx');
    const savedPkg = await OpcPackage.fromBytes(savedBytes);
    expect(savedPkg.hasPart('xl/drawings/drawing1.xml')).toBe(true);
    expect(savedPkg.hasPart('xl/drawings/drawing2.xml')).toBe(true);
    expect(savedPkg.getText('xl/worksheets/sheet1.xml') ?? '').toMatch(/<drawing r:id="[^"]+"\/>/);
    expect(savedPkg.getText('xl/worksheets/sheet2.xml') ?? '').toMatch(/<drawing r:id="[^"]+"\/>/);

    const reparsed = await readXlsxBytes(savedBytes, 'rels-only-dup.xlsx');
    expect(reparsed.sheets[0].drawings?.length).toBe(1);
    expect(reparsed.sheets[1].drawings?.length).toBe(1);
    expect(reparsed.sheets[0].drawingPath).not.toBe(reparsed.sheets[1].drawingPath);
  });
});
