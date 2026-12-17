/**
 * XLSB (Excel Binary Workbook) parser
 *
 * An .xlsb is the same zip package as an .xlsx (relationships, content types,
 * themes and drawings are still XML), but the workbook, worksheets, shared
 * strings, styles and comments are BIFF12 record streams instead of XML.
 * Each record is a type (1-2 bytes, 7 bits each) and a size (1-4 bytes,
 * 7 bits each) followed by the payload, as described in [MS-XLSB].
 *
 * This parser reads those records into the same styles and worksheet objects
 * the xlsx parser builds, then reuses its CSS, cell format, drawing and
 * workbook assembly steps, so both formats produce the same JSON.
 *
 * Formulas are BIFF12 token streams, decoded by the shared PTG decoder. A
 * formula that cannot be decoded faithfully keeps the value Excel cached.
 *
 * Record layouts were checked against files saved by Excel; calamine (MIT)
 * and SheetJS (Apache-2.0) were read as references for the record formats.
 */

import { loadAsBuffer, parse } from '../utils/loader.js';
import { readZipEntry } from '../utils/zip-utils.js';
import JSZip from 'jszip';
import { parser } from '@lemonadejs/html-to-json';
import {
    getColumnName,
    getCellNameFromCoords,
    findNodes,
    parseAttributes,
    convertWidthToPixels,
    getDefaultTheme,
    exclusions,
    excelValidationTypes,
    excelValidationOperations,
    readUInt16LE,
    readUInt32LE,
    readFloat64LE,
    rgb_tint
} from '../utils/helpers.js';
import { decodePTG } from '../utils/ptg-decoder.js';
import { styleToCSS, xfCellProps, parseDrawings, buildWorkbook, resolveZipPath } from './xlsx.js';

// Excel limits: XFD = 16384 columns, 1048576 rows
const MAX_COLUMNS = 16384;
const MAX_ROWS = 1048576;

// Record types used here ([MS-XLSB] 2.3.2)
const BRT = {
    ROW_HDR: 0x0000,
    CELL_BLANK: 0x0001,
    CELL_RK: 0x0002,
    CELL_ERROR: 0x0003,
    CELL_BOOL: 0x0004,
    CELL_REAL: 0x0005,
    CELL_ST: 0x0006,
    CELL_ISST: 0x0007,
    FMLA_STRING: 0x0008,
    FMLA_NUM: 0x0009,
    FMLA_BOOL: 0x000A,
    FMLA_ERROR: 0x000B,
    SHORT_BLANK: 0x000C,
    SHORT_ISST: 0x0012,
    SST_ITEM: 0x0013,
    NAME: 0x0027,
    FONT: 0x002B,
    FMT: 0x002C,
    FILL: 0x002D,
    BORDER: 0x002E,
    XF: 0x002F,
    COL_INFO: 0x003C,
    DVAL: 0x0040,
    CELL_RSTRING: 0x003E,
    BEGIN_WS_VIEW: 0x0089,
    WS_DIM: 0x0094,
    PANE: 0x0097,
    BUNDLE_SH: 0x009C,
    MERGE_CELL: 0x00B0,
    SUP_BOOK_SRC: 0x0163,
    SUP_SELF: 0x0165,
    SUP_SAME: 0x0166,
    EXTERN_SHEET: 0x016A,
    ARR_FMLA: 0x01AA,
    SHR_FMLA: 0x01AB,
    WS_FMT_INFO: 0x01E5,
    SHEET_PROTECTION: 0x0217,
    HLINK: 0x01EE,
    BEGIN_CELL_XFS: 0x0269,
    END_CELL_XFS: 0x026A,
    BEGIN_COMMENT: 0x027B,
    COMMENT_TEXT: 0x027D,
    SUP_ADDIN: 0x029B
};

const ERRORS = { 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0F: '#VALUE!', 0x17: '#REF!', 0x1D: '#NAME?', 0x24: '#NUM!', 0x2A: '#N/A', 0x2B: '#GETTING_DATA' };

// BrtFill fls ([MS-XLSB] 2.5.48), as the patternType names of styles.xml
const FILL_PATTERNS = ['none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical',
    'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp',
    'lightGrid', 'lightTrellis', 'gray125', 'gray0625'];

// Blxf dg ([MS-XLSB] 2.5.4), as the border style names of styles.xml
const BORDER_STYLES = [null, 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed',
    'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];

// BrtXF alc / alcv, as the alignment names of styles.xml. General (0) and
// bottom (2) are Excel's defaults, which styles.xml leaves out too
const H_ALIGN = [undefined, 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const V_ALIGN = ['top', 'center', undefined, 'justify', 'distributed'];

// BrtDVal valType / typOperator / errStyle, as the names of the sheet XML
const DV_TYPES = [null, 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'];
const DV_OPERATORS = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];

// Excel's default indexed palette (0-63); 64 and up are system colors
const INDEXED_COLORS = [
    '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
    '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
    '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
    '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
    '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
    '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
    '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
    '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'
];

const utf16 = new TextDecoder('utf-16le');

/**
 * Iterate the records of a BIFF12 stream as [type, payload]
 */
function* records(buf) {
    let p = 0;
    while (p < buf.length) {
        let type = buf[p++];
        if (type & 0x80) {
            if (p >= buf.length) return;
            type = (type & 0x7F) | ((buf[p++] & 0x7F) << 7);
        }
        let len = 0;
        for (let i = 0; i < 4; i++) {
            if (p >= buf.length) return;
            const b = buf[p++];
            len |= (b & 0x7F) << (7 * i);
            if (!(b & 0x80)) break;
        }
        if (p + len > buf.length) {
            throw new Error('XLSB record runs past the end of its part');
        }
        yield [type, buf.subarray(p, p + len)];
        p += len;
    }
}

/**
 * Read an XLWideString (32-bit character count + UTF-16LE) at off
 * @returns {[string, number]} The string and the offset after it
 */
function wideString(d, off) {
    if (off + 4 > d.length) {
        return ['', d.length];
    }
    const cch = readUInt32LE(d, off);
    if (cch === 0 || cch === 0xFFFFFFFF) {
        return ['', off + 4];
    }
    const end = off + 4 + cch * 2;
    if (end > d.length) {
        throw new Error('XLSB string runs past the end of its record');
    }
    return [utf16.decode(d.subarray(off + 4, end)), end];
}

/**
 * Read an RfX range (rwFirst, rwLast, colFirst, colLast) at off
 */
function readRange(d, off) {
    return {
        r1: readUInt32LE(d, off),
        r2: readUInt32LE(d, off + 4),
        c1: readUInt32LE(d, off + 8),
        c2: readUInt32LE(d, off + 12)
    };
}

/**
 * Decode an RkNumber: a 30-bit integer or the top 30 bits of a double, maybe divided by 100
 */
function readRk(d, off) {
    const rk = readUInt32LE(d, off);
    let value;
    if (rk & 0x02) {
        value = (rk | 0) >> 2;
    } else {
        const b = new Uint8Array(8);
        b[4] = d[off] & 0xFC;
        b[5] = d[off + 1];
        b[6] = d[off + 2];
        b[7] = d[off + 3];
        value = readFloat64LE(b, 0);
    }
    return rk & 0x01 ? value / 100 : value;
}

/**
 * Same clean-up the xlsx parser applies: drop Excel's internal prefixes (_xlfn. ...)
 */
function cleanFormula(formula) {
    exclusions.forEach(prefix => {
        formula = formula.replace(new RegExp(prefix.replace('.', '\\.'), 'gi'), '');
    });
    return formula;
}

async function readPart(zip, path) {
    const file = path && zip.file(path);
    return file ? readZipEntry(file, 'uint8array') : null;
}

/**
 * Relationships of a part, by id: { target (zip path, or the URL of an external target), type }
 */
async function readRels(zip, partPath) {
    const slash = partPath.lastIndexOf('/');
    const dir = partPath.slice(0, slash + 1);
    const rels = {};
    const file = zip.file(`${dir}_rels/${partPath.slice(slash + 1)}.rels`);
    if (!file) return rels;

    const parsed = parser(await readZipEntry(file, 'string'));
    findNodes(parsed, 'Relationship').forEach(node => {
        const a = parseAttributes(node);
        if (a.Id) {
            rels[a.Id] = {
                target: a.TargetMode === 'External' ? a.Target : resolveZipPath(dir, a.Target),
                type: a.Type || ''
            };
        }
    });
    return rels;
}

/**
 * BrtColor ([MS-XLSB] 2.4.324) as an ARGB hex string (FFRRGGBB), or null for automatic.
 * Excel also stores the final RGB of theme colors, tint included, which is used when present.
 */
function readColor(d, off, theme) {
    const flags = d[off];
    const type = flags >> 1;
    const index = d[off + 1];
    const rgb = [d[off + 4], d[off + 5], d[off + 6]].map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();

    switch (type) {
        case 1: // indexed
            return index < INDEXED_COLORS.length ? 'FF' + INDEXED_COLORS[index] : null;
        case 2: // rgb
            return 'FF' + rgb;
        case 3: { // theme
            if (flags & 0x01) {
                return 'FF' + rgb;
            }
            const base = theme.arrayColors[index];
            if (!base) return null;
            let tint = (d[off + 2] | (d[off + 3] << 8)) << 16 >> 16;
            tint = tint > 0 ? tint / 32767 : tint / 32768;
            return 'FF' + rgb_tint(base, tint).replace('#', '').toUpperCase();
        }
        default: // automatic
            return null;
    }
}

/**
 * Read xl/styles.bin into the styles object the xlsx parser builds from styles.xml
 */
async function parseStyles(zip, path) {
    const styles = { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: {} };
    const buf = await readPart(zip, path);
    if (!buf) return styles;

    const theme = getDefaultTheme();
    let inCellXfs = false;

    for (const [type, d] of records(buf)) {
        switch (type) {
            case BRT.FMT:
                styles.numFmts[readUInt16LE(d, 0)] = wideString(d, 2)[0];
                break;
            case BRT.FONT: {
                // dyHeight, grbit, bls, sss, uls, family, charset, unused, color, scheme, name
                const font = {};
                const name = wideString(d, 21)[0];
                if (name) font.name = name;
                font.size = String(readUInt16LE(d, 0) / 20);
                const color = readColor(d, 12, theme);
                // The default text color (automatic or theme dk1) is no style of its own
                const isDefaultText = d[12] >> 1 === 3 && d[13] === 1 && !(d[14] | d[15]);
                if (color && !isDefaultText) font.color = color;
                if (readUInt16LE(d, 4) >= 600) font.bold = true;
                if (readUInt16LE(d, 2) & 0x02) font.italic = true;
                if (d[8]) font.underline = true;
                if (readUInt16LE(d, 2) & 0x08) font.strike = true;
                styles.fonts.push(font);
                break;
            }
            case BRT.FILL: {
                // fls, fore color, back color, then the gradient
                const fill = {};
                const fls = readUInt32LE(d, 0);
                fill.patternType = FILL_PATTERNS[fls];
                if (fls > 0 && fls < FILL_PATTERNS.length) {
                    const fg = readColor(d, 4, theme);
                    if (fg) fill.fgColor = fg;
                    const bg = readColor(d, 12, theme);
                    if (bg) fill.bgColor = bg;
                }
                styles.fills.push(fill);
                break;
            }
            case BRT.BORDER: {
                // flags, then a Blxf (dg, reserved, color) for top, bottom, left, right and diagonal
                const border = {};
                [['top', 1], ['bottom', 11], ['left', 21], ['right', 31], ['diagonal', 41]].forEach(([side, off]) => {
                    const style = BORDER_STYLES[d[off]];
                    if (style) {
                        border[side] = { style };
                        const color = readColor(d, off + 2, theme);
                        if (color) border[side].color = color;
                    }
                });
                styles.borders.push(border);
                break;
            }
            case BRT.BEGIN_CELL_XFS:
                inCellXfs = true;
                break;
            case BRT.END_CELL_XFS:
                inCellXfs = false;
                break;
            case BRT.XF: {
                // Cell style XFs (the named styles) come first; only the cell XFs are indexed by cells
                if (!inCellXfs) break;
                const flags = readUInt16LE(d, 12);
                const xf = {
                    numFmtId: String(readUInt16LE(d, 2)),
                    fontId: String(readUInt16LE(d, 4)),
                    fillId: String(readUInt16LE(d, 6)),
                    borderId: String(readUInt16LE(d, 8)),
                    xfId: String(readUInt16LE(d, 0))
                };
                const horizontal = H_ALIGN[flags & 0x07];
                const vertical = V_ALIGN[(flags >> 3) & 0x07];
                const wrapText = (flags & 0x40) !== 0;
                if (horizontal || vertical || wrapText) {
                    xf.alignment = { horizontal, vertical, wrapText };
                }
                styles.cellXfs.push(xf);
                break;
            }
        }
    }

    return styles;
}

/**
 * Read xl/sharedStrings.bin: each BrtSSTItem is a RichStr (flags, XLWideString, runs)
 */
async function parseSharedStrings(zip, path) {
    const strings = [];
    const buf = await readPart(zip, path);
    if (!buf) return strings;
    for (const [type, d] of records(buf)) {
        if (type === BRT.SST_ITEM) {
            strings.push(wideString(d, 1)[0]);
        }
    }
    return strings;
}

/**
 * Read xl/workbook.bin: the sheets, the context 3-D references and names need, and the defined names
 */
async function parseWorkbook(zip, path, rels) {
    const buf = await readPart(zip, path);
    if (!buf) throw new Error('workbook.bin not found');

    const sheets = [];
    const names = [];
    const supbooks = [];
    let externSheets = [];

    for (const [type, d] of records(buf)) {
        switch (type) {
            case BRT.BUNDLE_SH: {
                // hsState, iTabID, strRelID, strName
                const state = readUInt32LE(d, 0);
                const [relId, next] = wideString(d, 8);
                const [name] = wideString(d, next);
                const rel = rels[relId];
                sheets.push({
                    name,
                    path: rel ? rel.target : null,
                    worksheet: !!rel && /\/worksheet$/.test(rel.type),
                    state: state === 1 ? 'hidden' : state === 2 ? 'veryHidden' : undefined
                });
                break;
            }
            case BRT.SUP_SELF:
            case BRT.SUP_SAME:
                supbooks.push({ type: 'self' });
                break;
            case BRT.SUP_BOOK_SRC:
                supbooks.push({ type: 'external', name: String(supbooks.filter(b => b.type === 'external').length + 1), sheetNames: [] });
                break;
            case BRT.SUP_ADDIN:
                supbooks.push({ type: 'addin', externNames: [] });
                break;
            case BRT.EXTERN_SHEET: {
                // cXti, then XTI entries: iSupBook, itabFirst, itabLast (-1: invalid, -2: workbook level)
                const count = Math.min(readUInt32LE(d, 0), Math.floor((d.length - 4) / 12));
                const tab = (v) => (v === 0xFFFFFFFF ? 0xFFFF : v === 0xFFFFFFFE ? 0xFFFE : v);
                externSheets = [];
                for (let i = 0; i < count; i++) {
                    const o = 4 + i * 12;
                    externSheets.push({ supbook: readUInt32LE(d, o), first: tab(readUInt32LE(d, o + 4)), last: tab(readUInt32LE(d, o + 8)) });
                }
                break;
            }
            case BRT.NAME: {
                // flags, chKey, itab, name, then the formula (cce, rgce, cb, rgcb)
                const flags = readUInt32LE(d, 0);
                const [name, next] = wideString(d, 9);
                const cce = next + 4 <= d.length ? readUInt32LE(d, next) : 0;
                const rgce = d.subarray(next + 4, next + 4 + cce);
                const cbAt = next + 4 + cce;
                const cb = cbAt + 4 <= d.length ? readUInt32LE(d, cbAt) : 0;
                names.push({
                    name,
                    func: (flags & 0x02) !== 0, // a function (future function, add-in), not a range
                    rgce,
                    extra: d.subarray(cbAt + 4, cbAt + 4 + cb)
                });
                break;
            }
        }
    }

    const context = { biff12: true, sheets: sheets.map(s => s.name), names, supbooks, externSheets };

    const definedNames = {};
    names.forEach(n => {
        if (n.func || !n.name || !n.rgce.length) return;
        try {
            definedNames[n.name] = cleanFormula(decodePTG(n.rgce, false, null, { ...context, extra: n.extra }));
        } catch (e) {
            // A name whose formula cannot be decoded is left out rather than emitted wrong
        }
    });

    return { sheets, definedNames, context };
}

/**
 * The formula of a BrtFmla* record: cce, rgce, cb, rgcb starting at off
 */
function readFormula(d, off) {
    if (off + 4 > d.length) return null;
    const cce = readUInt32LE(d, off);
    const rgce = d.subarray(off + 4, off + 4 + cce);
    const cbAt = off + 4 + cce;
    const cb = cbAt + 4 <= d.length ? readUInt32LE(d, cbAt) : 0;
    return { rgce, extra: d.subarray(cbAt + 4, cbAt + 4 + cb) };
}

/**
 * BrtDVal ([MS-XLSB] 2.4.356) as the validation object the xlsx parser builds from <dataValidation>:
 * flags, the ranges, error title, error, prompt title, prompt, then the two formulas.
 * The formulas are relative to the first cell of the first range.
 */
function parseValidation(d, context) {
    const flags = readUInt32LE(d, 0);
    const excelType = DV_TYPES[flags & 0x0F];
    if (!excelType) return null; // "any value": only an input message

    const count = readUInt32LE(d, 4);
    let off = 8;
    const ranges = [];
    for (let i = 0; i < count && off + 16 <= d.length; i++, off += 16) {
        ranges.push(readRange(d, off));
    }
    if (!ranges.length) return null;

    const [errorTitle, a] = wideString(d, off);
    const [error, b] = wideString(d, a);
    const [, c] = wideString(d, b);
    const [, e] = wideString(d, c);

    const anchor = { row: ranges[0].r1, col: ranges[0].c1 };
    const formulas = [];
    let next = e;
    for (let i = 0; i < 2; i++) {
        const formula = readFormula(d, next);
        if (!formula) break;
        next += 8 + formula.rgce.length + formula.extra.length;
        if (!formula.rgce.length) break;
        try {
            formulas.push(cleanFormula(decodePTG(formula.rgce, false, anchor, { ...context, extra: formula.extra })));
        } catch (err) {
            return null; // a validation with a wrong rule is worse than none
        }
    }

    const ref = (r) => {
        const start = getCellNameFromCoords(r.c1, r.r1);
        return r.r1 === r.r2 && r.c1 === r.c2 ? start : `${start}:${getCellNameFromCoords(r.c2, r.r2)}`;
    };
    const validationObj = { range: ranges.map(ref).join(' ') };

    if (excelValidationTypes[excelType]) {
        validationObj.type = excelValidationTypes[excelType];
    } else {
        validationObj.type = 'formula'; // custom
    }

    // stop -> reject, warning / information -> warning
    validationObj.action = ((flags >> 4) & 0x07) === 0 ? 'reject' : 'warning';

    // Between is the default, which the sheet XML leaves out
    const operator = DV_OPERATORS[(flags >> 20) & 0x0F];
    if (operator !== 'between' && excelValidationOperations[operator]) {
        validationObj.criteria = excelValidationOperations[operator];
    }

    if (error) {
        validationObj.text = error;
    } else if (errorTitle) {
        validationObj.text = errorTitle;
    }

    if (flags & 0x100) {
        validationObj.allowBlank = true;
    }

    if (formulas.length) {
        const formula1 = formulas[0];
        if (excelType === 'list') {
            validationObj.dropdown = true;
            if (!formula1.includes('!') && !formula1.includes(':')) {
                validationObj.value = formula1.split(',').map(v => v.trim().replace(/^"|"$/g, ''));
            } else {
                validationObj.value = [formula1];
            }
        } else {
            validationObj.value = formulas;
        }
    }

    return validationObj;
}

/**
 * Read the comments part of a sheet: BrtBeginComment (author, range) then BrtCommentText (RichStr)
 */
async function parseComments(zip, path) {
    const comments = {};
    const buf = await readPart(zip, path);
    if (!buf) return comments;
    let ref = null;
    for (const [type, d] of records(buf)) {
        if (type === BRT.BEGIN_COMMENT) {
            const range = readRange(d, 4);
            ref = getCellNameFromCoords(range.c1, range.r1);
        } else if (type === BRT.COMMENT_TEXT && ref) {
            const text = wideString(d, 1)[0];
            if (text) comments[ref] = text;
            ref = null;
        }
    }
    return comments;
}

/**
 * Read a worksheet part into the worksheet object the xlsx parser produces
 */
async function parseWorksheet(zip, sheet, sheetIndex, sharedStrings, styles, context) {
    const buf = await readPart(zip, sheet.path);
    if (!buf) return null;

    const rels = await readRels(zip, sheet.path);

    const result = {
        data: [],
        columns: [],
        rows: {},
        cells: {},
        style: {},
        mergeCells: {},
        comments: {},
        media: []
    };

    let maxRow = 0;
    let maxCol = 0;
    let defaultRowHeight = 300; // twips
    let row = 0;
    let col = -1;
    let firstView = true;
    let viewTop = 0;
    let viewLeft = 0;
    let pane = null;
    const hyperlinks = {};
    const validations = [];
    const sharedFormulas = []; // { range, rgce, extra, array }
    const pendingFormulas = []; // cells holding a PtgExp

    const setCell = (r, c, value, styleIdx) => {
        if (r > maxRow) maxRow = r;
        if (c > maxCol) maxCol = c;
        if (!result.data[r]) result.data[r] = [];
        result.data[r][c] = value;

        if (styleIdx) {
            const ref = getCellNameFromCoords(c, r);
            const css = styleToCSS(styleIdx, styles);
            if (css) {
                result.style[ref] = css;
            }
            const xf = styles.cellXfs[styleIdx];
            if (xf) {
                const cellProps = xfCellProps(xf, styles);
                if (Object.keys(cellProps).length > 0) {
                    result.cells[ref] = cellProps;
                }
            }
        }
    };

    for (const [type, d] of records(buf)) {
        // Cell records: the short forms (BrtShort*) have no column, the cell follows the previous one
        if (type >= BRT.CELL_BLANK && type <= BRT.SHORT_ISST || type === BRT.CELL_RSTRING) {
            const short = type >= BRT.SHORT_BLANK && type <= BRT.SHORT_ISST;
            const base = short ? type - (BRT.SHORT_BLANK - BRT.CELL_BLANK) : type;
            const o = short ? 4 : 8; // the value starts after the cell (column, style, flags)
            if (d.length < o) continue;
            col = short ? col + 1 : readUInt32LE(d, 0);
            if (col >= MAX_COLUMNS) continue;
            const styleIdx = (short ? readUInt32LE(d, 0) : readUInt32LE(d, 4)) & 0xFFFFFF;

            let value = '';
            let formula = null;
            switch (base) {
                case BRT.CELL_BLANK:
                    break;
                case BRT.CELL_RK:
                    value = readRk(d, o);
                    break;
                case BRT.CELL_ERROR:
                    value = ERRORS[d[o]] || '#N/A';
                    break;
                case BRT.CELL_BOOL:
                    value = d[o] !== 0;
                    break;
                case BRT.CELL_REAL:
                    value = readFloat64LE(d, o);
                    break;
                case BRT.CELL_ST:
                    value = wideString(d, o)[0];
                    break;
                case BRT.CELL_ISST:
                    value = sharedStrings[readUInt32LE(d, o)] || '';
                    break;
                case BRT.CELL_RSTRING:
                    value = wideString(d, o + 1)[0];
                    break;
                case BRT.FMLA_STRING: {
                    const [str, next] = wideString(d, o);
                    value = str;
                    formula = readFormula(d, next + 2);
                    break;
                }
                case BRT.FMLA_NUM:
                    value = readFloat64LE(d, o);
                    formula = readFormula(d, o + 10);
                    break;
                case BRT.FMLA_BOOL:
                    value = d[o] !== 0;
                    formula = readFormula(d, o + 3);
                    break;
                case BRT.FMLA_ERROR:
                    value = ERRORS[d[o]] || '#N/A';
                    formula = readFormula(d, o + 3);
                    break;
            }
            if (value === 0) value = 0; // -0

            if (formula && formula.rgce.length) {
                if (formula.rgce[0] === 0x01 && formula.rgce.length === 5) {
                    // PtgExp: the formula is a shared or array formula, resolved after the sheet
                    pendingFormulas.push({ row, col });
                } else {
                    try {
                        value = '=' + cleanFormula(decodePTG(formula.rgce, false, null, { ...context, extra: formula.extra }));
                    } catch (e) {
                        // Undecodable formula: keep the value Excel cached instead of emitting a wrong formula
                    }
                }
            }

            setCell(row, col, value, styleIdx);
            continue;
        }

        switch (type) {
            case BRT.WS_DIM: {
                const range = readRange(d, 0);
                maxRow = Math.min(range.r2, MAX_ROWS - 1);
                maxCol = Math.min(range.c2, MAX_COLUMNS - 1);
                break;
            }
            case BRT.BEGIN_WS_VIEW:
                // flags (fDspGrid is bit 2), xlView, rwTop, colLeft, ...
                if (firstView) {
                    firstView = false;
                    if (!(readUInt16LE(d, 0) & 0x04)) {
                        result.gridline = false;
                    }
                    viewTop = readUInt32LE(d, 6);
                    viewLeft = readUInt32LE(d, 10);
                }
                break;
            case BRT.PANE:
                // xnumXSplit, xnumYSplit, rwTop, colLeft, pnnAcct, flags (fFrozen, fFrozenNoSplit)
                if (!pane && d.length >= 29 && (d[28] & 0x03)) {
                    pane = { x: readFloat64LE(d, 0), y: readFloat64LE(d, 8) };
                }
                break;
            case BRT.WS_FMT_INFO: {
                // dxGCol (1/256 of a character, 0xFFFFFFFF when not set), cchDefColWidth, miyDefRwHeight
                const dxGCol = readUInt32LE(d, 0);
                if (dxGCol !== 0xFFFFFFFF) {
                    result.defaultColWidth = convertWidthToPixels(dxGCol / 256, 'char') + 'px';
                }
                defaultRowHeight = readUInt16LE(d, 6);
                break;
            }
            case BRT.COL_INFO: {
                // colFirst, colLast, coldx (1/256 of a character), ixfe, flags (fHidden)
                const first = readUInt32LE(d, 0);
                // Excel often defines columns up to 16384 for default styling: stop at the used range
                const last = Math.min(readUInt32LE(d, 4), maxCol);
                const width = readUInt32LE(d, 8) / 256 || 10;
                const hidden = (readUInt16LE(d, 16) & 0x01) !== 0;
                for (let c = first; c <= last; c++) {
                    const column = {
                        width: convertWidthToPixels(width, 'char'),
                        title: getColumnName(c),
                        type: 'text'
                    };
                    if (hidden) {
                        column.visible = false;
                    }
                    result.columns[c] = column;
                }
                break;
            }
            case BRT.ROW_HDR: {
                // rw, ixfe, miyRw (twips), flags, flags (fDyZero: hidden, fUnsynced: custom height)
                row = readUInt32LE(d, 0);
                col = -1;
                if (row >= MAX_ROWS) {
                    row = MAX_ROWS - 1;
                    break;
                }
                const height = readUInt16LE(d, 8);
                // styles.xml only has a height (ht) when it is not the sheet default
                const rowProps = {
                    height: (d[11] & 0x20) || height !== defaultRowHeight ? height / 20 : 21
                };
                if (d[11] & 0x10) {
                    rowProps.visible = false;
                }
                result.rows[row] = rowProps;
                if (row > maxRow) maxRow = row;
                break;
            }
            case BRT.SHR_FMLA:
            case BRT.ARR_FMLA: {
                // range, then (array formulas only) a flags byte, then the formula
                const formula = readFormula(d, type === BRT.ARR_FMLA ? 17 : 16);
                if (formula && formula.rgce.length) {
                    sharedFormulas.push({ range: readRange(d, 0), ...formula, array: type === BRT.ARR_FMLA });
                }
                break;
            }
            case BRT.MERGE_CELL: {
                const range = readRange(d, 0);
                if (range.r2 >= MAX_ROWS || range.c2 >= MAX_COLUMNS) break;
                result.mergeCells[getCellNameFromCoords(range.c1, range.r1)] = [range.c2 - range.c1 + 1, range.r2 - range.r1 + 1];
                if (range.r2 > maxRow) maxRow = range.r2;
                if (range.c2 > maxCol) maxCol = range.c2;
                break;
            }
            case BRT.DVAL: {
                const validation = parseValidation(d, context);
                if (validation) validations.push(validation);
                break;
            }
            case BRT.SHEET_PROTECTION: {
                // protpwd, then 4-byte flags: fLocked (the sheet is protected), then what users may still do
                // (1: allowed), the opposite of the sheet XML attributes, which are 1 when the action is protected
                if (d.length < 66) break;
                const flag = (i) => readUInt32LE(d, 2 + i * 4);
                if (!flag(0)) break;
                const configObj = {};
                if (flag(6)) configObj.allowInsertColumn = true;
                if (flag(9)) configObj.allowDeleteColumn = true;
                if (flag(7)) configObj.allowInsertRow = true;
                if (flag(10)) configObj.allowDeleteRow = true;
                result.locked = Object.keys(configObj).length > 0 ? configObj : true;
                if (!flag(15)) result.selectUnLockedCells = false;
                if (!flag(11)) result.selectLockedCells = false;
                break;
            }
            case BRT.HLINK: {
                // range, relId (external target), location (inside the workbook), tooltip, display
                const range = readRange(d, 0);
                const [relId, next] = wideString(d, 16);
                const [location] = wideString(d, next);
                const rel = relId && rels[relId];
                const url = rel ? rel.target : location;
                if (url) {
                    hyperlinks[getCellNameFromCoords(range.c1, range.r1)] = url;
                }
                break;
            }
        }
    }

    // Shared formulas hold relative references, decoded at each cell; an array formula belongs to its first cell
    pendingFormulas.forEach(({ row: r, col: c }) => {
        const shared = sharedFormulas.find(f => r >= f.range.r1 && r <= f.range.r2 && c >= f.range.c1 && c <= f.range.c2);
        if (!shared || (shared.array && (r !== shared.range.r1 || c !== shared.range.c1))) return;
        try {
            const cellContext = shared.array ? null : { row: r, col: c };
            result.data[r][c] = '=' + cleanFormula(decodePTG(shared.rgce, false, cellContext, { ...context, extra: shared.extra }));
        } catch (e) {
            // Keep the cached value
        }
    });

    if (validations.length > 0) {
        result.validations = validations;
    }

    // Comments
    const commentsRel = Object.values(rels).find(rel => /\/comments$/.test(rel.type));
    if (commentsRel) {
        const comments = await parseComments(zip, commentsRel.target);
        if (Object.keys(comments).length > 0) {
            result.comments = comments;
        }
    }

    // Hyperlinks, as cell options like the xlsx parser
    Object.keys(hyperlinks).forEach(ref => {
        if (!result.cells[ref]) {
            result.cells[ref] = {};
        }
        if (!result.cells[ref].options) {
            result.cells[ref].options = {};
        }
        result.cells[ref].options.url = hyperlinks[ref];
        if (!result.cells[ref].type) {
            result.cells[ref].type = 'text';
        }
    });

    // Frozen panes
    if (pane) {
        if (pane.x >= 1) {
            result.freezeColumns = Array.from({ length: Math.min(pane.x, MAX_COLUMNS) }, (_, i) => i + viewLeft);
        }
        if (pane.y >= 1) {
            result.freezeRows = Array.from({ length: Math.min(pane.y, MAX_ROWS) }, (_, i) => i + viewTop);
        }
    }

    // Drawings, images and charts are XML in xlsb too
    const media = await parseDrawings(zip, sheetIndex);
    if (media.length > 0) {
        result.media = media;
    }

    // Fill empty cells
    for (let r = 0; r <= maxRow; r++) {
        if (!result.data[r]) result.data[r] = [];
        for (let c = 0; c <= maxCol; c++) {
            if (result.data[r][c] === undefined) {
                result.data[r][c] = '';
            }
        }
    }

    // Fill missing columns
    for (let c = 0; c <= maxCol; c++) {
        if (!result.columns[c]) {
            result.columns[c] = {
                width: 100,
                title: getColumnName(c),
                type: 'text'
            };
        }
    }

    // Add minDimensions [columns, rows]
    result.minDimensions = [maxCol + 1, maxRow + 1];

    return result;
}

/**
 * Parse XLSB file - works in both Browser and Node.js
 * @param {string|File|Uint8Array} input - File path (Node.js), File object (Browser), or buffer
 * @param {Object} options - Parser options
 * @param {Function} options.onload - Callback when parsing completes
 * @param {Function} options.onerror - Callback when parsing fails
 * @returns {Promise<object>} Jspreadsheet Pro format
 */
export async function parseXLSB(input, options = {}) {
    return parse(async (inp) => {
        const zip = await JSZip.loadAsync(await loadAsBuffer(inp));

        const workbookPath = 'xl/workbook.bin';
        const rels = await readRels(zip, workbookPath);
        const partOf = (suffix, fallback) => {
            const rel = Object.values(rels).find(r => r.type.endsWith(suffix));
            return rel ? rel.target : fallback;
        };

        const sharedStrings = await parseSharedStrings(zip, partOf('/sharedStrings', 'xl/sharedStrings.bin'));
        const styles = await parseStyles(zip, partOf('/styles', 'xl/styles.bin'));
        const { sheets, definedNames, context } = await parseWorkbook(zip, workbookPath, rels);

        const entries = [];
        for (let i = 0; i < sheets.length; i++) {
            const sheet = sheets[i];
            // Chart sheets, dialog sheets and macro sheets have no cells
            if (!sheet.worksheet) continue;
            const sheetData = await parseWorksheet(zip, sheet, i + 1, sharedStrings, styles, context);
            if (sheetData) {
                entries.push({ sheet, sheetData });
            }
        }

        return buildWorkbook(entries, definedNames);
    }, input, options);
}
