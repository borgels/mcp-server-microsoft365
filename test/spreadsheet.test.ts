import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  MAX_SPREADSHEET_BYTES,
  SpreadsheetError,
  columnLetters,
  columnNumber,
  excelDate,
  openSpreadsheet,
  parseRange,
  type SpreadsheetFailure,
} from '../src/spreadsheet.js';
import { workbook, zip } from './xlsx-fixture.js';

function failure(run: () => unknown): SpreadsheetFailure | undefined {
  try {
    run();
  } catch (error) {
    if (error instanceof SpreadsheetError) return error.code;
    throw error;
  }
  return undefined;
}

const fixture = readFileSync(new URL('./fixtures/salg-uge.xlsx', import.meta.url));

describe('an .xlsx saved by another program (openpyxl)', () => {
  it('lists the sheets with the hidden one marked, and reads the first visible sheet', () => {
    const book = openSpreadsheet(fixture, 'salg-uge.xlsx');
    expect(book.format).toBe('xlsx');
    expect(book.sheets).toEqual([
      { index: 1, name: 'Uge 47', hidden: false },
      { index: 2, name: 'Skjult', hidden: true },
      { index: 3, name: 'Uge 48', hidden: false },
    ]);
    const rows = book.read(undefined);
    expect(rows.sheet).toBe('Uge 47');
    expect(rows.columns).toEqual(['Kæde', 'Produkt', 'Antal', 'Beløb', 'Dato']);
    expect(rows.rows).toEqual([
      ['Kæde Nord', 'Kaffe', 12, 1234.5, '2026-11-16'],
      ['Kæde Syd', 'Te', 3, 99.95, '2026-11-17'],
      ['Kæde Nord', 'Te & kage <special>', 7, 1000, '2026-11-18'],
    ]);
    expect(rows.rowNumbers).toEqual([2, 3, 4]);
    expect(rows.totalRows).toBe(3);
    expect(rows.nextOffset).toBeNull();
    expect(rows.truncated).toBeUndefined();
  });

  it('reads a sheet by name (any case) or by number', () => {
    const book = openSpreadsheet(fixture, 'salg-uge.xlsx');
    expect(book.read('uge 48').rows).toEqual([['Kæde Øst', 'Kaffe', 5]]);
    expect(book.read(3).sheet).toBe('Uge 48');
    expect(failure(() => book.read('Uge 49'))).toBe('sheet_not_found');
    expect(failure(() => book.read(9))).toBe('sheet_not_found');
  });
});

describe('cells', () => {
  const book = openSpreadsheet(
    workbook(
      [
        {
          name: 'Ark1',
          sheetData: [
            '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c><c r="E1" t="s"><v>4</v></c><c r="F1" t="s"><v>5</v></c></row>',
            // A formula with its cached value, a formula string, an inline rich string, a boolean, an error, dates.
            '<row r="2"><c r="A2"><f>SUM(1,2)</f><v>3</v></c><c r="B2" t="str"><f>"x"&amp;"y"</f><v>xy</v></c><c r="C2" t="inlineStr"><is><r><t>Rig </t></r><r><t>tekst</t></r></is></c><c r="D2" t="b"><v>1</v></c><c r="E2" t="e"><v>#DIV/0!</v></c><c r="F2" s="1"><v>46342</v></c></row>',
            // A formula without a cached value is empty; a time-of-day and a date and time; a custom date format.
            '<row r="3"><c r="A3"><f>NOW()</f></c><c r="B3" s="2"><v>46342.5</v></c><c r="C3" s="1"><v>0.25</v></c><c r="D3" s="3"><v>1234.5</v></c><c r="E3" t="s"><v>6</v></c></row>',
          ].join(''),
        },
      ],
      { sharedStrings: ['Sum', 'Formel', 'Tekst', 'Sand', 'Fejl', 'Dato', 'Linje_x000D_skift & <tegn>'] },
    ),
    'celler.xlsx',
  );

  it('gives cached values, never evaluating a formula, and dates by their style', () => {
    const rows = book.read(undefined);
    expect(rows.columns).toEqual(['Sum', 'Formel', 'Tekst', 'Sand', 'Fejl', 'Dato']);
    expect(rows.rows[0]).toEqual([3, 'xy', 'Rig tekst', true, '#DIV/0!', '2026-11-16']);
    expect(rows.rows[1]).toEqual([null, '2026-11-16T12:00:00', '06:00:00', 1234.5, 'Linje\rskift & <tegn>', null]);
  });

  it('names columns without a header row A, B, C, and an empty or repeated header by letter or number', () => {
    const plain = book.read(undefined, { headerRow: 0 });
    expect(plain.columns).toEqual(['A', 'B', 'C', 'D', 'E', 'F']);
    expect(plain.totalRows).toBe(3);
    const repeated = openSpreadsheet(
      workbook([{ name: 'A', sheetData: '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>0</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c><c r="C2"><v>3</v></c></row>' }], {
        sharedStrings: ['Navn'],
      }),
      'x.xlsx',
    ).read(undefined);
    expect(repeated.columns).toEqual(['Navn', 'B', 'Navn (2)']);
  });

  it('reads the 1904 date system', () => {
    const book1904 = openSpreadsheet(workbook([{ name: 'A', sheetData: '<row r="1"><c r="A1" s="1"><v>0</v></c></row>' }], { date1904: true }), 'x.xlsx');
    expect(book1904.read(undefined, { headerRow: 0 }).rows).toEqual([['1904-01-01']]);
    expect(excelDate(1, false)).toBe('1899-12-31');
  });
});

describe('paging, ranges and limits', () => {
  const data = Array.from({ length: 30 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}"><v>${i + 1}</v></c><c r="B${i + 2}"><v>${(i + 1) * 10}</v></c><c r="C${i + 2}"><v>0</v></c></row>`).join('');
  const book = openSpreadsheet(
    workbook([{ name: 'Tal', sheetData: `<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>${data}<row r="32"/><row r="33"><c r="C33" s="0"/></row>` }], {
      sharedStrings: ['Nr', 'Beløb', 'Nul'],
    }),
    'tal.xlsx',
  );

  it('pages with offset and limit, and says where to go on', () => {
    const first = book.read(undefined, { limit: 10 });
    expect(first.rows.map(row => row[0])).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(first.totalRows).toBe(30);
    expect(first.nextOffset).toBe(10);
    expect(first.truncated).toBe('row_limit');
    const last = book.read(undefined, { offset: 25, limit: 10 });
    expect(last.rows.map(row => row[0])).toEqual([26, 27, 28, 29, 30]);
    expect(last.nextOffset).toBeNull();
  });

  it('stops at the cell limit and says so', () => {
    const page = book.read(undefined, { limit: 30, maxCells: 30 });
    expect(page.rows).toHaveLength(10);
    expect(page.truncated).toBe('cell_limit');
    expect(page.nextOffset).toBe(10);
  });

  it('reads an area only, with its first row as the header unless another is named', () => {
    const area = book.read(undefined, { range: 'B1:B4' });
    expect(area.columns).toEqual(['Beløb']);
    expect(area.rows).toEqual([[10], [20], [30]]);
    const noHeader = book.read(undefined, { range: 'A5:B6', headerRow: 0 });
    expect(noHeader.columns).toEqual(['A', 'B']);
    expect(noHeader.rows).toEqual([[4, 40], [5, 50]]);
    const columnsOnly = book.read(undefined, { range: 'B:C', limit: 1 });
    expect(columnsOnly.columns).toEqual(['Beløb', 'Nul']);
  });

  it('parses A1 ranges and refuses anything else', () => {
    expect(parseRange('$A$1:$C$9')).toEqual({ firstColumn: 1, lastColumn: 3, firstRow: 1, lastRow: 9 });
    expect(parseRange('3:400')).toMatchObject({ firstRow: 3, lastRow: 400, firstColumn: 1 });
    for (const bad of ['A1:B2:C3', 'Ark1!A1', '1A', 'B5:A1', 'AAAA1', '']) {
      if (bad === '') expect(parseRange(bad).firstRow).toBe(1);
      else expect(() => parseRange(bad), bad).toThrow(RangeError);
    }
    expect(columnNumber('XFD')).toBe(16384);
    expect(columnLetters(28)).toBe('AB');
  });
});

describe('what is refused', () => {
  it('a file over the size limit, before it is opened', () => {
    expect(failure(() => openSpreadsheet(Buffer.alloc(MAX_SPREADSHEET_BYTES + 1), 'stor.xlsx'))).toBe('too_large');
  });

  it('a zip bomb: a part that unpacks past the cap stops at the cap, whatever size the zip claims', () => {
    // 200 MB of zeros deflate to about 200 KB, and the headers claim 1 KB.
    const zeros = Buffer.alloc(200 * 1024 * 1024);
    const sheet = `<row r="1"><c r="A1"><v>1</v></c></row>`;
    const parts = [
      { name: '_rels/.rels', content: '<Relationships><Relationship Id="r" Type="x/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: 'xl/workbook.xml', content: '<workbook><sheets><sheet name="A" r:id="r1"/></sheets></workbook>' },
      { name: 'xl/_rels/workbook.xml.rels', content: '<Relationships><Relationship Id="r1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>' },
      { name: 'xl/worksheets/sheet1.xml', content: Buffer.concat([Buffer.from(`<worksheet><sheetData>${sheet}`), zeros]), claimedSize: 1024 },
    ];
    const book = openSpreadsheet(zip(parts), 'bombe.xlsx');
    expect(failure(() => book.read(undefined))).toBe('unpacked_too_large');
  });

  it('a zip with too many entries, an encrypted entry, or no workbook', () => {
    const many = zip(Array.from({ length: 5_001 }, (_, i) => ({ name: `x/${i}.xml`, content: '', stored: true })));
    expect(failure(() => openSpreadsheet(many, 'mange.xlsx'))).toBe('unpacked_too_large');
    const encrypted = zip([{ name: 'xl/workbook.xml', content: '<workbook/>', encrypted: true }]);
    expect(failure(() => openSpreadsheet(encrypted, 'x.xlsx'))).toBe('unsupported_format');
    const word = zip([{ name: 'word/document.xml', content: '<document/>' }]);
    expect(failure(() => openSpreadsheet(word, 'brev.xlsx'))).toBe('not_spreadsheet');
    const broken = Buffer.concat([Buffer.from('PK\x03\x04'), Buffer.alloc(100)]);
    expect(failure(() => openSpreadsheet(broken, 'x.xlsx'))).toBe('invalid_file');
  });

  it('reads attributes in linear time, and refuses a tag over 64 KB, so a tiny file cannot hang the server', () => {
    const rels = '<Relationships><Relationship Id="r1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>';
    const bookWith = (sheetTag: string) =>
      zip([
        { name: 'xl/workbook.xml', content: `<workbook><sheets>${sheetTag}</sheets></workbook>` },
        { name: 'xl/_rels/workbook.xml.rels', content: rels },
        { name: 'xl/worksheets/sheet1.xml', content: '<worksheet><sheetData/></worksheet>' },
      ]);
    // A long run with no whitespace or "=" made a backtracking pattern take time by the square of its length.
    const run = 'x'.repeat(30_000);
    const started = Date.now();
    const book = openSpreadsheet(bookWith(`<sheet ${run} name="Ark" ${run}="1" r:id="r1"/>`), 'x.xlsx');
    expect(book.sheets[0]!.name).toBe('Ark');
    expect(Date.now() - started).toBeLessThan(1_000);
    expect(failure(() => openSpreadsheet(bookWith(`<sheet name="A" ${'x'.repeat(70_000)}/>`), 'x.xlsx'))).toBe('invalid_file');
  });

  it('a DOCTYPE in a part (no entity is ever expanded)', () => {
    expect(openSpreadsheet(workbook([{ name: 'A', sheetData: '' }]), 'x.xlsx').read(undefined).rows).toEqual([]);
    const withDoctype = zip([
      { name: 'xl/workbook.xml', content: '<!DOCTYPE x [<!ENTITY a "aaaa">]><workbook><sheets><sheet name="&a;"/></sheets></workbook>' },
    ]);
    expect(failure(() => openSpreadsheet(withDoctype, 'x.xlsx'))).toBe('invalid_file');
  });

  it('old .xls, .xlsb and password-protected workbooks (OLE files), and files of other kinds', () => {
    const ole = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    expect(failure(() => openSpreadsheet(ole, 'gammel.xls'))).toBe('unsupported_format');
    expect(failure(() => openSpreadsheet(ole, 'beskyttet.xlsx'))).toBe('unsupported_format');
    expect(failure(() => openSpreadsheet(Buffer.from('x'), 'binær.xlsb'))).toBe('unsupported_format');
    expect(failure(() => openSpreadsheet(Buffer.from('%PDF-1.7'), 'faktura.pdf'))).toBe('not_spreadsheet');
    expect(failure(() => openSpreadsheet(Buffer.from('a,b\u0000'), 'x.csv'))).toBe('not_spreadsheet');
  });
});

describe('CSV', () => {
  it('semicolons and Danish numbers, with a BOM, quotes and a line break in a field', () => {
    const text = '﻿Kæde;Produkt;Beløb;Antal;Konto\r\n"Kæde Nord";"Kaffe; mørk";1.234,50;12;0045\r\nKæde Syd;"Te ""grøn""\nlinje 2";-99,95;3;1234567890123456\r\n';
    const book = openSpreadsheet(Buffer.from(text, 'utf8'), 'salg.csv');
    expect(book.format).toBe('csv');
    expect(book.sheets).toEqual([{ index: 1, name: 'salg', hidden: false }]);
    const rows = book.read(undefined);
    expect(rows.columns).toEqual(['Kæde', 'Produkt', 'Beløb', 'Antal', 'Konto']);
    expect(rows.rows).toEqual([
      ['Kæde Nord', 'Kaffe; mørk', 1234.5, 12, '0045'],
      ['Kæde Syd', 'Te "grøn"\nlinje 2', -99.95, 3, '1234567890123456'],
    ]);
  });

  it('commas with dot decimals, tabs, Excel\'s sep= line, and a delimiter given', () => {
    expect(openSpreadsheet(Buffer.from('a,b\n"1,000.50",2.5\n'), 'x.csv').read(undefined).rows).toEqual([[1000.5, 2.5]]);
    expect(openSpreadsheet(Buffer.from('a\tb\n1,5\t2\n'), 'x.tsv').read(undefined).rows).toEqual([[1.5, 2]]);
    expect(openSpreadsheet(Buffer.from('sep=|\na|b\n1|2\n'), 'x.csv').read(undefined).rows).toEqual([[1, 2]]);
    expect(openSpreadsheet(Buffer.from('a;b\n1.5;2\n'), 'x.csv', { decimalSeparator: '.' }).read(undefined).rows).toEqual([[1.5, 2]]);
    expect(openSpreadsheet(Buffer.from('a,b;c\n1,2;3\n'), 'x.csv', { delimiter: ',' }).read(undefined).columns).toEqual(['a', 'b;c']);
  });

  it('Windows-1252 and UTF-16 text', () => {
    const latin = Buffer.from([0x4b, 0xe6, 0x64, 0x65, 0x3b, 0x42, 0x0a, 0xc6, 0x62, 0x6c, 0x65, 0x3b, 0x31, 0x0a]);
    expect(openSpreadsheet(latin, 'x.csv').read(undefined)).toMatchObject({ columns: ['Kæde', 'B'], rows: [['Æble', 1]] });
    const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('Navn\tTal\nØl\t2\n', 'utf16le')]);
    expect(openSpreadsheet(utf16, 'x.txt').read(undefined).rows).toEqual([['Øl', 2]]);
  });
});
