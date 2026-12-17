import { expect } from 'chai';
import fs from 'fs';
import JSZip from 'jszip';
import tabularjs, { detectFormat } from '../src/parser.js';
import { decodePTG } from '../src/utils/ptg-decoder.js';

// --- A minimal BIFF12 writer, enough to build test workbooks ---------------

const u8 = (...v) => v;
const u16 = (v) => [v & 0xFF, (v >> 8) & 0xFF];
const u32 = (v) => [v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF, (v >>> 24) & 0xFF];
const f64 = (v) => {
    const b = new Uint8Array(8);
    new DataView(b.buffer).setFloat64(0, v, true);
    return [...b];
};
const wide = (s) => {
    const out = u32(s.length);
    for (let i = 0; i < s.length; i++) out.push(...u16(s.charCodeAt(i)));
    return out;
};
const rfx = (r1, r2, c1, c2) => [...u32(r1), ...u32(r2), ...u32(c1), ...u32(c2)];
const cell = (col, style = 0) => [...u32(col), ...u32(style)];

// Record: type (7 bits per byte, 2 bytes max) + size (7 bits per byte) + payload
function record(type, payload = []) {
    const out = [];
    if (type > 0x7F) {
        out.push((type & 0x7F) | 0x80, type >> 7);
    } else {
        out.push(type);
    }
    let len = payload.length;
    do {
        let b = len & 0x7F;
        len >>= 7;
        if (len) b |= 0x80;
        out.push(b);
    } while (len);
    return [...out, ...payload];
}

// A formula: cce, rgce, cb, rgcb
const formula = (rgce, extra = []) => [...u32(rgce.length), ...rgce, ...u32(extra.length), ...extra];

// Tokens
const ptgRef = (row, col, rowRel = true, colRel = true) => [0x44, ...u32(row), ...u16(col | (rowRel ? 0x8000 : 0) | (colRel ? 0x4000 : 0))];
const ptgRefN = (dRow, dCol) => [0x4C, ...u32(dRow), ...u16((dCol & 0x3FFF) | 0xC000)];
const ptgArea = (r1, r2, c1, c2) => [0x25, ...u32(r1), ...u32(r2), ...u16(c1 | 0xC000), ...u16(c2 | 0xC000)];
const ptgStr = (s) => {
    const out = [0x17, ...u16(s.length)];
    for (let i = 0; i < s.length; i++) out.push(...u16(s.charCodeAt(i)));
    return out;
};
const ptgInt = (v) => [0x1E, ...u16(v)];

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Build an .xlsb package
 * @param {Object} parts
 * @param {Array<number[]>} parts.sheets - sheet streams (records already concatenated)
 * @param {string[]} [parts.strings] - shared strings
 * @param {number[]} [parts.styles] - styles.bin stream
 * @param {number[]} [parts.workbookExtra] - records after BrtEndBundleShs (extern sheets, names)
 * @param {Object} [parts.sheetRels] - per sheet index: [{id, type, target, external}]
 * @param {Object} [parts.files] - extra zip entries
 * @param {number[]} [parts.states] - sheet states (0 visible, 1 hidden, 2 very hidden)
 */
async function buildXlsb({ sheets, strings, styles, workbookExtra = [], sheetRels = {}, files = {}, names, states = [] }) {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');

    const sheetNames = names || sheets.map((_, i) => `Sheet${i + 1}`);
    let wb = [...record(0x83)];
    sheets.forEach((_, i) => {
        wb.push(...record(0x9C, [...u32(states[i] || 0), ...u32(i + 1), ...wide(`rId${i + 1}`), ...wide(sheetNames[i])]));
    });
    wb.push(...record(0x90), ...workbookExtra, ...record(0x84));
    zip.file('xl/workbook.bin', new Uint8Array(wb));

    const rels = sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.bin"/>`);
    if (strings) {
        rels.push(`<Relationship Id="rIdS" Type="${REL}/sharedStrings" Target="sharedStrings.bin"/>`);
        const sst = [...record(0x9F, [...u32(strings.length), ...u32(strings.length)])];
        strings.forEach(s => sst.push(...record(0x13, [0, ...wide(s)])));
        sst.push(...record(0xA0));
        zip.file('xl/sharedStrings.bin', new Uint8Array(sst));
    }
    if (styles) {
        rels.push(`<Relationship Id="rIdT" Type="${REL}/styles" Target="styles.bin"/>`);
        zip.file('xl/styles.bin', new Uint8Array(styles));
    }
    zip.file('xl/_rels/workbook.bin.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);

    sheets.forEach((stream, i) => {
        zip.file(`xl/worksheets/sheet${i + 1}.bin`, new Uint8Array(stream));
        if (sheetRels[i]) {
            const r = sheetRels[i].map(x => `<Relationship Id="${x.id}" Type="${REL}/${x.type}" Target="${x.target}"${x.external ? ' TargetMode="External"' : ''}/>`);
            zip.file(`xl/worksheets/_rels/sheet${i + 1}.bin.rels`, `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r.join('')}</Relationships>`);
        }
    });
    Object.entries(files).forEach(([name, bytes]) => zip.file(name, new Uint8Array(bytes)));

    return zip.generateAsync({ type: 'uint8array' });
}

// A sheet stream: dimension, then the rows given as [rowIndex, cellRecords[], rowHeaderPayload?]
function sheetStream(dim, rows, before = [], after = []) {
    const out = [...record(0x81), ...record(0x94, rfx(...dim)), ...before, ...record(0x91)];
    rows.forEach(([r, cells, hdr]) => {
        out.push(...record(0x00, hdr || [...u32(r), ...u32(0), ...u16(300), 0, 0, 0, ...u32(0)]));
        cells.forEach(c => out.push(...c));
    });
    out.push(...record(0x92), ...after, ...record(0x82));
    return out;
}

const parse = async (parts) => tabularjs(await buildXlsb(parts));

// ---------------------------------------------------------------------------

describe('XLSB parser', () => {
    describe('Format detection', () => {
        it('should detect an xlsb package by its binary workbook', async () => {
            const bytes = await buildXlsb({ sheets: [sheetStream([0, 0, 0, 0], [])] });
            expect(await detectFormat(bytes)).to.equal('xlsb');
        });

        it('should parse an xlsb renamed to .xlsx or forced as xlsx-less buffer', async () => {
            const bytes = await buildXlsb({ sheets: [sheetStream([0, 0, 0, 0], [[0, [record(0x05, [...cell(0), ...f64(1.5)])]]])] });
            const asXlsx = await tabularjs(bytes, { extension: 'xlsb' });
            expect(asXlsx.worksheets[0].data[0][0]).to.equal(1.5);
            const sniffed = await tabularjs(bytes);
            expect(sniffed.worksheets[0].data[0][0]).to.equal(1.5);
        });
    });

    describe('Cell values', () => {
        it('should read every cell record type', async () => {
            const result = await parse({
                strings: ['shared'],
                sheets: [sheetStream([0, 0, 0, 8], [[0, [
                    record(0x01, cell(0)), // blank
                    record(0x02, [...cell(1), ...u32((42 << 2) | 0x02)]), // RK integer
                    record(0x02, [...cell(2), ...u32((1234 << 2) | 0x03)]), // RK integer / 100
                    record(0x02, [...cell(3), ...f64(2.5).slice(4)]), // RK double (top 30 bits)
                    record(0x03, [...cell(4), 0x07]), // error
                    record(0x04, [...cell(5), 1]), // bool
                    record(0x05, [...cell(6), ...f64(-0)]), // real
                    record(0x06, [...cell(7), ...wide('inline')]), // string
                    record(0x07, [...cell(8), ...u32(0)]) // shared string
                ]]])]
            });
            expect(result.worksheets[0].data[0]).to.deep.equal(['', 42, 12.34, 2.5, '#DIV/0!', true, 0, 'inline', 'shared']);
            expect(Object.is(result.worksheets[0].data[0][6], -0)).to.equal(false);
        });

        it('should place short cell records after the previous cell', async () => {
            const result = await parse({
                strings: ['a', 'b'],
                sheets: [sheetStream([0, 0, 0, 3], [[0, [
                    record(0x07, [...cell(1), ...u32(0)]),
                    record(0x12, [...u32(0), ...u32(1)]), // BrtShortIsst -> C1
                    record(0x10, [...u32(0), ...f64(7)]) // BrtShortReal -> D1
                ]]])]
            });
            expect(result.worksheets[0].data[0]).to.deep.equal(['', 'a', 'b', 7]);
        });

        it('should read rich strings', async () => {
            const result = await parse({
                sheets: [sheetStream([0, 0, 0, 0], [[0, [record(0x3E, [...cell(0), 1, ...wide('rich'), ...u32(1), ...u16(0), ...u16(0)])]]])]
            });
            expect(result.worksheets[0].data[0][0]).to.equal('rich');
        });

        it('should keep UTF-16 text', async () => {
            const result = await parse({ strings: ['Ünïcødé ✓ 日本'], sheets: [sheetStream([0, 0, 0, 0], [[0, [record(0x07, [...cell(0), ...u32(0)])]]])] });
            expect(result.worksheets[0].data[0][0]).to.equal('Ünïcødé ✓ 日本');
        });
    });

    describe('Formulas', () => {
        it('should decode cell formulas', async () => {
            const result = await parse({
                sheets: [sheetStream([0, 0, 0, 3], [[0, [
                    record(0x05, [...cell(0), ...f64(2)]),
                    record(0x05, [...cell(1), ...f64(3)]),
                    record(0x09, [...cell(2), ...f64(6), ...u16(0), ...formula([...ptgRef(0, 0), ...ptgRef(0, 1), 0x05])]),
                    record(0x08, [...cell(3), ...wide('big'), ...u16(0), ...formula([...ptgRef(0, 2), ...ptgInt(5), 0x0D, ...ptgStr('big'), ...ptgStr('small'), 0x42, 3, ...u16(1)])])
                ]]])]
            });
            expect(result.worksheets[0].data[0].slice(2)).to.deep.equal(['=A1*B1', '=IF(C1>5,"big","small")']);
        });

        it('should resolve shared formulas at each cell', async () => {
            const exp = (row) => formula([0x01, ...u32(row)]);
            const shared = record(0x1AB, [...rfx(0, 2, 1, 1), ...formula([...ptgRefN(0, -1), ...ptgInt(2), 0x05])]);
            const result = await parse({
                sheets: [sheetStream([0, 2, 0, 1], [
                    [0, [record(0x05, [...cell(0), ...f64(1)]), record(0x09, [...cell(1), ...f64(2), ...u16(0), ...exp(0)]), shared]],
                    [1, [record(0x05, [...cell(0), ...f64(2)]), record(0x09, [...cell(1), ...f64(4), ...u16(0), ...exp(0)])]],
                    [2, [record(0x05, [...cell(0), ...f64(3)]), record(0x09, [...cell(1), ...f64(6), ...u16(0), ...exp(0)])]]
                ])]
            });
            expect(result.worksheets[0].data.map(r => r[1])).to.deep.equal(['=A1*2', '=A2*2', '=A3*2']);
        });

        it('should give an array formula to its first cell only', async () => {
            const exp = formula([0x01, ...u32(0)]);
            const array = record(0x1AA, [...rfx(0, 1, 0, 0), 0, ...formula([...ptgArea(0, 1, 1, 1), 0x19, 0x10, ...u16(0)])]);
            const result = await parse({
                sheets: [sheetStream([0, 1, 0, 1], [
                    [0, [record(0x09, [...cell(0), ...f64(3), ...u16(0), ...exp]), array, record(0x05, [...cell(1), ...f64(1)])]],
                    [1, [record(0x09, [...cell(0), ...f64(4), ...u16(0), ...exp]), record(0x05, [...cell(1), ...f64(2)])]]
                ])]
            });
            expect(result.worksheets[0].data.map(r => r[0])).to.deep.equal(['=SUM(B1:B2)', 4]);
        });

        it('should keep the cached value of a formula it cannot decode', async () => {
            const result = await parse({
                sheets: [sheetStream([0, 0, 0, 0], [[0, [record(0x09, [...cell(0), ...f64(9), ...u16(0), ...formula([0x18, 0x19, ...new Array(12).fill(0)])])]]])]
            });
            expect(result.worksheets[0].data[0][0]).to.equal(9);
        });

        it('should decode 3-D references and defined names', async () => {
            const workbookExtra = [
                ...record(0x161),
                ...record(0x165), // BrtSupSelf
                ...record(0x16A, [...u32(1), ...u32(0), ...u32(1), ...u32(1)]), // XTI -> sheet 2
                ...record(0x162),
                // _xlfn.CONCAT (a function name), then Rate = 0.2
                ...record(0x27, [...u32(0x2000B), 0, ...u32(0xFFFFFFFF), ...wide('_xlfn.CONCAT'), ...formula([0x1C, 0x1D])]),
                ...record(0x27, [...u32(0), 0, ...u32(0xFFFFFFFF), ...wide('Rate'), ...formula([0x1F, ...f64(0.2)])])
            ];
            const ref3d = [0x3A, ...u16(0), ...u32(0), ...u16(0xC000)];
            const result = await parse({
                names: ['Data', 'Other Sheet'],
                workbookExtra,
                sheets: [
                    sheetStream([0, 0, 0, 1], [[0, [
                        record(0x09, [...cell(0), ...f64(0), ...u16(0), ...formula([...ref3d, 0x23, ...u32(2), 0x05])]),
                        record(0x08, [...cell(1), ...wide(''), ...u16(0), ...formula([0x23, ...u32(1), ...ptgStr('a'), ...ptgStr('b'), 0x42, 3, ...u16(255)])])
                    ]]]),
                    sheetStream([0, 0, 0, 0], [])
                ]
            });
            expect(result.worksheets[0].data[0]).to.deep.equal(["='Other Sheet'!A1*Rate", '=CONCAT("a","b")']);
            expect(result.definedNames).to.deep.equal({ Rate: '0.2' });
        });
    });

    describe('Styles', () => {
        const color = (type, index, rgb = [0, 0, 0]) => [(type << 1) | 1, index, 0, 0, ...rgb, 0xFF];
        const font = ({ size = 11, bold, italic, underline, strike, colorBytes = color(3, 1), name = 'Calibri' }) => record(0x2B, [
            ...u16(size * 20), ...u16((italic ? 0x02 : 0) | (strike ? 0x08 : 0)), ...u16(bold ? 700 : 400), ...u16(0),
            underline ? 1 : 0, 2, 0, 0, ...colorBytes, 2, ...wide(name)
        ]);
        const fill = (fls, fg) => record(0x2D, [...u32(fls), ...fg, ...color(1, 64), ...new Array(52).fill(0)]);
        const blxf = (dg, c = color(0, 0)) => [dg, 0, ...c];
        const border = (sides = {}) => record(0x2E, [0, ...blxf(sides.top || 0), ...blxf(sides.bottom || 0), ...blxf(sides.left || 0), ...blxf(sides.right || 0), ...blxf(0)]);
        const xf = (fmt, fontId, fillId, borderId, flags = 0x1010) => record(0x2F, [...u16(0), ...u16(fmt), ...u16(fontId), ...u16(fillId), ...u16(borderId), 0, 0, ...u16(flags), ...u16(0)]);

        it('should convert fonts, fills, borders, alignment and number formats', async () => {
            const styles = [
                ...record(0x267, u32(1)), ...record(0x2C, [...u16(164), ...wide('0.0%')]), ...record(0x268),
                ...record(0x263, u32(2)), ...font({}), ...font({ bold: true, italic: true, underline: true, colorBytes: color(2, 0, [0xFF, 0, 0]) }), ...record(0x264),
                ...record(0x25B, u32(2)), ...fill(0, color(0, 0)), ...fill(1, color(3, 4, [0x15, 0x60, 0x82])), ...record(0x25C),
                ...record(0x265, u32(2)), ...border(), ...border({ bottom: 2 }), ...record(0x266),
                ...record(0x272, u32(1)), ...xf(0, 0, 0, 0), ...record(0x273), // cell style XFs are not cell formats
                ...record(0x269, u32(2)), ...xf(0, 0, 0, 0), ...xf(164, 1, 1, 1, 0x1000 | 0x40 | (1 << 3) | 2), ...record(0x26A)
            ];
            const result = await parse({
                styles,
                sheets: [sheetStream([0, 0, 0, 0], [[0, [record(0x05, [...cell(0, 1), ...f64(0.25)])]]])]
            });
            const sheet = result.worksheets[0];
            const css = result.style[sheet.style.A1];
            expect(css).to.equal('font-family: Calibri; font-size: 11pt; font-weight: bold; font-style: italic; text-decoration: underline; color: #FF0000; background-color: #156082; border-bottom: 2px solid #000; text-align: center; vertical-align: middle; white-space: pre-wrap');
            expect(sheet.cells.A1).to.deep.equal({ format: '0.0%', align: 'center', wrap: true });
        });
    });

    describe('Sheet layout', () => {
        it('should read columns, rows, merges, panes, gridlines and hidden sheets', async () => {
            const before = [
                ...record(0x85),
                ...record(0x89, [...u16(0x03D8), ...u32(0), ...u32(0), ...u32(0), ...new Array(16).fill(0)]), // no fDspGrid
                ...record(0x97, [...f64(1), ...f64(2), ...u32(2), ...u32(1), ...u32(0), 0x01]),
                ...record(0x86),
                ...record(0x1E5, [...u32(0xFFFFFFFF), ...u16(8), ...u16(300), ...u16(0), 0, 0]),
                ...record(0x186),
                ...record(0x3C, [...u32(0), ...u32(0), ...u32(20 * 256), ...u32(0), ...u16(0x0002)]),
                ...record(0x3C, [...u32(1), ...u32(1), ...u32(0), ...u32(0), ...u16(0x0003)]),
                ...record(0x187)
            ];
            const after = [...record(0xB1, u32(1)), ...record(0xB0, rfx(2, 3, 0, 2)), ...record(0xB2)];
            const rowHdr = (r, height, flags) => [...u32(r), ...u32(0), ...u16(height), 0, flags, 0, ...u32(0)];
            const result = await parse({
                names: ['Shown', 'Hidden'],
                states: [0, 1],
                sheets: [
                    sheetStream([0, 3, 0, 2], [[0, [], rowHdr(0, 600, 0x20)], [1, [], rowHdr(1, 300, 0x10)]], before, after),
                    sheetStream([0, 0, 0, 0], [])
                ]
            });

            const sheet = result.worksheets[0];
            expect(sheet.columns[0].width).to.equal(Math.round(20 * 8.43));
            expect(sheet.columns[1].visible).to.equal(false);
            expect(sheet.rows[0]).to.deep.equal({ height: 30 });
            expect(sheet.rows[1]).to.deep.equal({ height: 21, visible: false });
            expect(sheet.mergeCells).to.deep.equal({ A3: [3, 2] });
            expect(sheet.freezeColumns).to.deep.equal([0]);
            expect(sheet.freezeRows).to.deep.equal([0, 1]);
            expect(sheet.gridline).to.equal(false);
            expect(sheet.minDimensions).to.deep.equal([3, 4]);
            expect(result.worksheets[1].worksheetState).to.equal('hidden');
        });

        it('should read hyperlinks and comments', async () => {
            const after = [
                ...record(0x1EE, [...rfx(0, 0, 0, 0), ...wide('rId1'), ...wide(''), ...wide(''), ...wide('')]),
                ...record(0x1EE, [...rfx(1, 1, 0, 0), ...u32(0xFFFFFFFF), ...wide('Sheet1!A1'), ...wide(''), ...wide('')])
            ];
            const comments = [
                ...record(0x274), ...record(0x276), ...record(0x278, wide('Author')), ...record(0x277), ...record(0x279),
                ...record(0x27B, [...u32(0), ...rfx(1, 1, 1, 1), ...new Array(16).fill(0)]),
                ...record(0x27D, [1, ...wide('A note'), ...u32(1), ...u16(0), ...u16(0)]),
                ...record(0x27C), ...record(0x27A), ...record(0x275)
            ];
            const result = await parse({
                sheets: [sheetStream([0, 1, 0, 1], [], [], after)],
                sheetRels: { 0: [{ id: 'rId1', type: 'hyperlink', target: 'https://example.com/', external: true }, { id: 'rId2', type: 'comments', target: '../comments1.bin' }] },
                files: { 'xl/comments1.bin': comments }
            });
            const sheet = result.worksheets[0];
            expect(sheet.cells.A1.options.url).to.equal('https://example.com/');
            expect(sheet.cells.A2.options.url).to.equal('Sheet1!A1');
            expect(sheet.comments).to.deep.equal({ B2: 'A note' });
        });

        it('should read data validations and sheet protection', async () => {
            const dval = (flags, ranges, error, f1, f2 = []) => record(0x40, [
                ...u32(flags), ...u32(ranges.length), ...ranges.flatMap(r => rfx(...r)),
                ...u32(0xFFFFFFFF), ...(error ? wide(error) : u32(0xFFFFFFFF)), ...u32(0xFFFFFFFF), ...u32(0xFFFFFFFF),
                ...formula(f1), ...formula(f2)
            ]);
            const protection = [...u16(0), ...u32(1), ...[0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 1, 0, 0, 0, 1].flatMap(u32)];
            const after = [
                ...record(0x217, protection),
                ...record(0x23D, new Array(18).fill(0)),
                dval(0x000C0103, [[1, 4, 6, 6]], null, ptgStr('Small,Medium,Large')),
                dval(0x000C0101, [[2, 2, 1, 1]], 'Between 1 and 10', ptgInt(1), ptgInt(10)),
                dval(0x007C0106, [[2, 2, 3, 3]], null, ptgInt(20)),
                dval(0x000C0107, [[2, 2, 4, 4]], null, [...ptgRefN(0, 0), ...ptgInt(0), 0x0D]),
                ...record(0x23E)
            ].flat();
            const result = await parse({ names: ['Form'], sheets: [sheetStream([0, 4, 0, 6], [], [], after)] });
            expect(result.validations).to.deep.equal([
                { range: 'Form!G2:G5', type: 'list', action: 'reject', allowBlank: true, dropdown: true, value: ['Small', 'Medium', 'Large'] },
                { range: 'Form!B3', type: 'number', action: 'reject', text: 'Between 1 and 10', allowBlank: true, value: ['1', '10'] },
                { range: 'Form!D3', type: 'textLength', action: 'reject', criteria: '<=', allowBlank: true, value: ['20'] },
                { range: 'Form!E3', type: 'formula', action: 'reject', allowBlank: true, value: ['E3>0'] }
            ]);
            expect(result.worksheets[0].locked).to.deep.equal({ allowInsertColumn: true });
            expect(result.worksheets[0].selectLockedCells).to.equal(undefined);
        });
    });

    describe('Malformed input', () => {
        it('should reject a record that runs past its part', async () => {
            const bytes = await buildXlsb({ sheets: [[...record(0x81), 0x05, 0x7F, 1, 2]] });
            let error;
            try {
                await tabularjs(bytes);
            } catch (e) {
                error = e;
            }
            expect(error && error.message).to.match(/runs past the end/);
        });

        it('should report a package without workbook.bin', async () => {
            const zip = new JSZip();
            zip.file('xl/worksheets/sheet1.bin', new Uint8Array([0x81, 0]));
            let error;
            try {
                await tabularjs(await zip.generateAsync({ type: 'uint8array' }), { extension: 'xlsb' });
            } catch (e) {
                error = e;
            }
            expect(error && error.message).to.match(/workbook\.bin not found/);
        });
    });

    describe('BIFF12 tokens', () => {
        const ctx = { biff12: true };

        it('should read 32-bit rows', () => {
            expect(decodePTG(new Uint8Array(ptgRef(1048575, 16383, false, false)), false, null, ctx)).to.equal('$XFD$1048576');
        });

        it('should apply signed relative offsets', () => {
            const tokens = new Uint8Array([...ptgRefN(-1, -2)]);
            expect(decodePTG(tokens, false, { row: 5, col: 5 }, ctx)).to.equal('D5');
        });

        it('should read array constants', () => {
            const extra = [...u32(1), ...u32(4), 0x00, ...f64(1), 0x01, ...u16(1), ...u16(97), 0x02, 1, 0x04, 0x2A, 0, 0, 0];
            const tokens = new Uint8Array([0x60, ...new Array(14).fill(0)]);
            expect(decodePTG(tokens, false, null, { ...ctx, extra: new Uint8Array(extra) })).to.equal('{1,"a",TRUE,#N/A}');
        });

        it('should leave BIFF8 decoding unchanged', () => {
            expect(decodePTG(new Uint8Array([0x24, 0x00, 0x00, 0x01, 0xC0]))).to.equal('B1');
        });
    });

    // Excel-saved pairs: the same workbook as .xlsx and .xlsb must give the same JSON
    describe('Excel-saved files (samples/)', () => {
        const normalize = (r) => {
            r = structuredClone(r);
            r.worksheets.forEach(w => {
                Object.keys(w.style || {}).forEach(k => { w.style[k] = r.style[w.style[k]]; });
            });
            delete r.style;
            return r;
        };

        ['test1', 'gigante_grape_city'].forEach(name => {
            it(`should match the xlsx output for ${name}`, async function () {
                if (!fs.existsSync(`samples/${name}.xlsb`) || !fs.existsSync(`samples/${name}.xlsx`)) this.skip();
                this.timeout(20000);
                const x = await tabularjs(fs.readFileSync(`samples/${name}.xlsx`));
                const b = await tabularjs(fs.readFileSync(`samples/${name}.xlsb`));
                expect(normalize(b)).to.deep.equal(normalize(x));
            });
        });

        it('should match the xlsx output for validations and protection', async function () {
            if (!fs.existsSync('samples/xlsb-form.xlsb')) this.skip();
            const x = normalize(await tabularjs(fs.readFileSync('samples/xlsb-form.xlsx')));
            const b = normalize(await tabularjs(fs.readFileSync('samples/xlsb-form.xlsb')));
            // Conditional formatting is not read from xlsb yet
            x.validations = x.validations.filter(v => v.action !== 'format');
            expect(b).to.deep.equal(x);
        });

        it('should read the formulas, layout and links of the features workbook', async function () {
            if (!fs.existsSync('samples/xlsb-features.xlsb')) this.skip();
            const b = await tabularjs(fs.readFileSync('samples/xlsb-features.xlsb'));
            const d = b.worksheets[0].data;
            expect(d.slice(1, 6).map(r => r.slice(3, 7))).to.deep.equal([2, 3, 4, 5, 6].map(r => [`=B${r}*C${r}`, `=$B$2+B${r}`, `=SUM($B${r}:C${r})`, `=SUM($B${r}:D${r})`]));
            expect(d.slice(8, 24).map(r => r[3])).to.deep.equal([
                "='Other Sheet'!A1*2", "=SUM('Other Sheet'!A1:A3)", '=IF(D8>10,"big","small")', '=VLOOKUP("Item 3",A2:D6,4,FALSE)',
                '=XLOOKUP("Item 4",A2:A6,D2:D6)', '=CONCAT(A2,"-",A3)', '=SUM(B2:B6*C2:C6)', '=ROUND(-D8/3,2)%', '=1/0', '=TRUE',
                '=SUM({1,2,3})', '=SINGLE(MyRate)*D8', '=AVERAGE(MyRange)', '=TODAY()', '=LEN("He said ""hi""")',
                '=SUMIFS(D2:D6,B2:B6,">2",A2:A6,"<>Item 5")'
            ]);
            expect(b.definedNames).to.deep.equal({ MyRange: 'Data!$D$2:$D$6', MyRate: '0.2' });
            expect(b.worksheets[0].freezeRows).to.deep.equal([0]);
            expect(b.worksheets[1].gridline).to.equal(false);
            expect(b.worksheets[0].cells.A31.options.url).to.equal('https://jspreadsheet.com/');
            expect(b.worksheets[0].comments).to.deep.equal({ A30: 'A note here' });
            // Theme colors: Excel stores the final RGB (tint applied) in xlsb
            const style = (ref) => b.style[b.worksheets[0].style[ref]];
            expect(style('B3')).to.include('background-color: #F7C7AC');
        });
    });
});
