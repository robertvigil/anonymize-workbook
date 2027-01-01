/**
 * Undo AnonymizeWorkbook.ts: turn fake values back into the real ones.
 *
 * Reads the same "map_*" sheets in reverse (column B back to column A).
 * Sheets renamed to anything else, such as "_map_*", are ignored.
 *
 * For each source column:
 *   all values fake   restored
 *   all values real   skipped, nothing to do
 *   anything else     reported as a problem
 *
 * Everything is checked first. If there is any problem, the script stops
 * and changes nothing.
 *
 * Run on a COPY. The result contains the real data again.
 */
const MAP_PREFIX = "map_";
const FIRST_PAIR_ROW = 4; // 0-based, so row 5

type CellValue = string | number | boolean;

interface Source {
  label: string;
  sheet: ExcelScript.Worksheet;
  col: number;
  values: string[]; // without the header
}

interface Target {
  label: string;
  range: ExcelScript.Range;
  lookup: Map<string, CellValue>;
}

function main(workbook: ExcelScript.Workbook) {
  const problems: string[] = [];
  const targets: Target[] = [];
  const claimed = new Set<string>();
  const mapSheets = workbook.getWorksheets().filter(s => isMap(s));
  if (mapSheets.length === 0) throw new Error(`No "${MAP_PREFIX}*" sheets found.`);

  // 1. Read each map sheet and check every column it lists.
  for (const mapSheet of mapSheets) {
    const rows = readFromA1(mapSheet);
    const lookup = readLookup(mapSheet, rows, problems);
    const results = new Set(Array.from(lookup.values()).map(v => text(v)));

    for (const source of findSources(workbook, mapSheet, rows, problems)) {
      if (claimed.has(source.label)) {
        problems.push(`${source.label}: listed more than once`);
        continue;
      }
      claimed.add(source.label);
      if (source.values.length === 0) continue;

      const values = source.values.filter(v => v !== "");
      const unknown = Array.from(new Set(values.filter(v => !lookup.has(v))));
      if (unknown.length > 0) {
        if (values.every(v => results.has(v))) {
          console.log(`${source.label}: already real, skipped`);
          continue;
        }
        problems.push(`${source.label}: ${unknown.length} values not in the anonymized column of `
          + `${mapSheet.getName()}, e.g. ${unknown.slice(0, 10).join(", ")}.`);
        continue;
      }
      const range = source.sheet.getRangeByIndexes(1, source.col, source.values.length, 1);
      if (range.getFormulas().some(row => text(row[0]).startsWith("="))) {
        problems.push(`${source.label}: contains formulas, convert them to values first`);
        continue;
      }
      targets.push({ label: source.label, range, lookup });
    }
  }

  // 2. Stop before writing if anything is wrong.
  if (problems.length > 0) {
    throw new Error(`Nothing was changed. Problems:\n${problems.join("\n")}`);
  }

  // 3. Write each block of filled cells. Blank cells are never touched.
  for (const target of targets) {
    const values = target.range.getValues();
    let count = 0;
    let block: CellValue[][] = [];
    for (let r = 0; r <= values.length; r++) {
      const value = r < values.length ? text(values[r][0]) : "";
      if (value !== "") {
        block.push([target.lookup.get(value) as CellValue]);
      } else if (block.length > 0) {
        target.range.getCell(r - block.length, 0).getResizedRange(block.length - 1, 0).setValues(block);
        count += block.length;
        block = [];
      }
    }
    console.log(`${target.label}: ${count} values restored`);
  }
}

/** Read the pairs as anonymized -> original, recording anything unsafe. */
function readLookup(mapSheet: ExcelScript.Worksheet, rows: CellValue[][],
    problems: string[]): Map<string, CellValue> {
  const name = mapSheet.getName();
  const lookup = new Map<string, CellValue>();
  const originals = new Set<string>();
  const fakes = new Set<string>();
  if (rows.length <= FIRST_PAIR_ROW) return lookup;

  const formulas = mapSheet.getRangeByIndexes(FIRST_PAIR_ROW, 0, rows.length - FIRST_PAIR_ROW, 2).getFormulas();
  if (formulas.some(row => row.some(f => text(f).startsWith("=")))) {
    problems.push(`${name}: still has a live formula. Run GenerateMaps again to freeze it`);
  }
  for (let r = FIRST_PAIR_ROW; r < rows.length; r++) {
    const original = cell(rows, r, 0);
    const anonymized = cell(rows, r, 1);
    if (original === "" && anonymized === "") continue;
    if (original === "" || anonymized === "") {
      problems.push(`${name} row ${r + 1}: original or anonymized is blank`);
      continue;
    }
    if (originals.has(original)) problems.push(`${name} row ${r + 1}: duplicate original "${original}"`);
    if (fakes.has(anonymized.toLowerCase())) {
      problems.push(`${name} row ${r + 1}: duplicate anonymized "${anonymized}"`);
    }
    originals.add(original);
    fakes.add(anonymized.toLowerCase());
    lookup.set(anonymized, rows[r][0]);
  }
  return lookup;
}

/** One source per column from B onwards: row 1 = sheet, row 2 = header text. */
function findSources(workbook: ExcelScript.Workbook, mapSheet: ExcelScript.Worksheet,
    rows: CellValue[][], problems: string[]): Source[] {
  const name = mapSheet.getName();
  const sources: Source[] = [];
  if (cell(rows, 0, 0) !== "source_sheet" || cell(rows, 1, 0) !== "source_column") {
    problems.push(`${name}: A1 must say source_sheet and A2 source_column`);
    return sources;
  }
  let listed = 0;
  for (let c = 1; c < rows[0].length; c++) {
    const sheetName = cell(rows, 0, c);
    const header = cell(rows, 1, c);
    if (sheetName === "" && header === "") continue;
    listed++;
    const sheet = workbook.getWorksheets()
      .find(s => !isMap(s) && s.getName().toLowerCase() === sheetName.toLowerCase());
    if (!sheet) {
      problems.push(`${name}: source sheet "${sheetName}" not found`);
      continue;
    }
    const data = readFromA1(sheet);
    let found = false;
    for (let col = 0; data.length > 0 && header !== "" && col < data[0].length; col++) {
      if (text(data[0][col]).toLowerCase() !== header.toLowerCase()) continue;
      found = true;
      sources.push({
        label: `${sheet.getName()}.${text(data[0][col])}`,
        sheet, col,
        values: data.slice(1).map(row => text(row[col])),
      });
    }
    if (!found) problems.push(`${name}: no column "${header}" on sheet "${sheetName}"`);
  }
  if (listed === 0) problems.push(`${name}: no sources listed in rows 1 and 2`);
  return sources;
}

function isMap(sheet: ExcelScript.Worksheet): boolean {
  return sheet.getName().toLowerCase().startsWith(MAP_PREFIX);
}

/** Values from A1 to the end of the used range, or [] for an empty sheet. */
function readFromA1(sheet: ExcelScript.Worksheet): CellValue[][] {
  const used = sheet.getUsedRange(true);
  return used ? sheet.getRange("A1").getBoundingRect(used).getValues() : [];
}

function cell(rows: CellValue[][], r: number, c: number): string {
  return r < rows.length && c < rows[r].length ? text(rows[r][c]) : "";
}

function text(value: CellValue): string {
  return String(value).trim();
}
