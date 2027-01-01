/**
 * Fill each "map_*" lookup sheet with fake values, using Faker in a =PY cell.
 * Companion to AnonymizeWorkbook.ts.
 *
 *        A              B              C            D ...
 *   1    source_sheet   customers      orders       one column per source
 *   2    source_column  company_name   ship_name    header text in row 1
 *   3    faker_method   company
 *   5+   original       anonymized
 *
 * The originals are the unique values from all the sources together.
 *
 * Run it TWICE:
 *   1st run  writes a =PY cell. Wait for the values to appear.
 *   2nd run  freezes them as plain values, so they can't change later.
 *
 * Existing pairs are never changed. If the sources contain values that are not
 * in the map yet, only those are added, below the existing pairs.
 *
 * Python in Excel runs in Microsoft's cloud, so the source columns are sent there.
 *
 * Useful faker_method values (function name only, no brackets or settings):
 *
 *   People and places
 *     name             Allison Hill
 *     company          Doyle Ltd
 *     street_address   43321 Brittany Bypass
 *     city, postcode, phone_number, email, job
 *
 *   Products and projects
 *     catch_phrase     Sharable bifurcated algorithm   can be over 60 characters
 *     street_name      Brittany Bypass                 short, good for sites
 *
 *   Short IDs
 *     swift8           UDAXGBRP   8 characters, all capitals
 *
 *   Avoid for IDs:
 *     numerify (013), hexify (3087), and sometimes license_plate   Excel may
 *       turn all-digit values into numbers and drop leading zeros.
 *
 * Fake values are unique even ignoring case, as Excel lookups do. A method with
 * few possible values (job, last_name) can run out, which shows as #PYTHON!.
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

interface Plan {
  message: string;
  apply?: () => void;
}

function main(workbook: ExcelScript.Workbook) {
  const mapSheets = workbook.getWorksheets().filter(s => isMap(s));
  if (mapSheets.length === 0) throw new Error(`No "${MAP_PREFIX}*" sheets found.`);

  // Read every sheet before writing to any: a write makes other =PY cells recalculate.
  const plans = mapSheets.map(s => makePlan(workbook, s));
  plans.forEach((plan, i) => {
    if (plan.apply) plan.apply();
    console.log(`${mapSheets[i].getName()}: ${plan.message}`);
  });
}

function makePlan(workbook: ExcelScript.Workbook, mapSheet: ExcelScript.Worksheet): Plan {
  const rows = readFromA1(mapSheet);
  const pairRows = Math.max(rows.length - FIRST_PAIR_ROW, 0);
  const pairs: CellValue[][] = rows.slice(FIRST_PAIR_ROW).map(row => [row[0], row.length > 1 ? row[1] : ""]);

  // A formula in column A means Python output is waiting to be frozen.
  if (pairRows > 0) {
    const live = mapSheet.getRangeByIndexes(FIRST_PAIR_ROW, 0, pairRows, 1).getFormulas()
      .findIndex(row => text(row[0]).startsWith("="));
    if (live >= 0) {
      const output = pairs.slice(live);
      const ready = output.every(p => text(p[0]) !== "" && text(p[1]) !== "" && !text(p[0]).startsWith("#"));
      if (!ready) {
        return { message: `Python has not finished, or shows an error. Check A${FIRST_PAIR_ROW + live + 1}, then run again` };
      }
      return {
        message: `froze ${output.length} pairs as values`,
        apply: () => {
          const range = mapSheet.getRangeByIndexes(FIRST_PAIR_ROW + live, 0, output.length, 2);
          range.setNumberFormat("@"); // Text, so values like 01307 keep their zero
          range.setValues(output);
        },
      };
    }
  }

  const problems: string[] = [];
  const sources = findSources(workbook, mapSheet, rows, problems);
  if (problems.length > 0) return { message: `skipped. ${problems.join("; ")}` };

  // Which source values are not in the map yet?
  const originals = new Set(pairs.map(p => text(p[0])).filter(v => v !== ""));
  const fakes = new Set(pairs.map(p => text(p[1])).filter(v => v !== ""));
  const missing = new Set<string>();
  for (const source of sources) {
    for (const value of source.values) {
      if (value === "" || originals.has(value)) continue;
      if (fakes.has(value)) {
        return { message: `skipped. ${source.label} already contains fake values, e.g. ${value}` };
      }
      missing.add(value);
    }
  }
  if (missing.size === 0) return { message: `complete, ${originals.size} pairs` };

  const method = cell(rows, 2, 1);
  if (!/^[a-z][a-z0-9_]*$/.test(method)) {
    return { message: `${missing.size} values missing. faker_method (B3) is "${method}", expected something like name or swift8` };
  }

  // Add them below the last existing pair.
  let used = pairs.length;
  while (used > 0 && text(pairs[used - 1][0]) === "" && text(pairs[used - 1][1]) === "") used--;
  const addresses = sources.filter(s => s.values.length > 0)
    .map(s => s.sheet.getRangeByIndexes(0, s.col, s.values.length + 1, 1).getAddress());
  const existing = used > 0 ? mapSheet.getRangeByIndexes(FIRST_PAIR_ROW, 0, used, 2).getAddress() : "";
  const code = pythonCode(addresses, existing, method);
  return {
    message: `writing =PY for ${missing.size} ${used > 0 ? "new " : ""}values. Wait for them, then run again to freeze`,
    apply: () => {
      const start = mapSheet.getRangeByIndexes(FIRST_PAIR_ROW + used, 0, 1, 1);
      start.setNumberFormat("General"); // a formula in a Text cell would not run
      start.setFormula(`=PY("${code.replace(/"/g, '""')}",0)`);
    },
  };
}

/** Each source address includes its header, so xl() always returns a table. */
function pythonCode(addresses: string[], existing: string, method: string): string {
  return [
    "from faker import Faker",
    "Faker.seed(42)",
    "fake = Faker()",
    "def clean(v):",
    "    if v is None or v != v:",
    "        return ''",
    "    if isinstance(v, float) and v.is_integer():",
    "        v = int(v)",
    "    return str(v).strip()",
    "sources = [",
    ...addresses.map(a => `    xl("${a}"),`),
    "]",
    "originals = [clean(v) for s in sources for v in s.iloc[1:, 0]]",
    existing === "" ? "old = []" : `old = [[clean(v) for v in row] for row in xl("${existing}").values.tolist()]`,
    "done = {row[0] for row in old}",
    "taken = {v.lower() for v in originals} | {v.lower() for row in old for v in row}",
    "pairs = []",
    "for original in dict.fromkeys(originals):",
    "    if original == '' or original in done:",
    "        continue",
    "    for attempt in range(20000):",
    `        new = clean(fake.${method}())`,
    "        if new.lower() not in taken:",
    "            break",
    "    else:",
    `        raise ValueError('${method} ran out of unique values')`,
    "    taken.add(new.lower())",
    "    pairs.append([original, new])",
    "pairs",
  ].join("\n");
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
