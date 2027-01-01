/**
 * Switch all lookup sheets on ("map_*") or off ("_map_*") by renaming them.
 * Companion to GenerateMaps.ts, AnonymizeWorkbook.ts and RestoreWorkbook.ts,
 * which only use sheets named "map_*".
 *
 *   Any sheet is on    turns them ALL off
 *   All are off        turns them ALL on
 *
 * So a mix of on and off becomes all off, and a second run turns all on.
 * Only sheet names change. If any rename isn't possible, none are made.
 */
const ON = "map_";
const OFF = "_map_";
const MAX_NAME_LENGTH = 31; // Excel's limit for sheet names

function main(workbook: ExcelScript.Workbook) {
  const sheets = workbook.getWorksheets();
  const on = sheets.filter(s => s.getName().toLowerCase().startsWith(ON));
  const off = sheets.filter(s => s.getName().toLowerCase().startsWith(OFF));
  if (on.length + off.length === 0) {
    throw new Error(`No "${ON}*" or "${OFF}*" sheets found.`);
  }

  const turnOff = on.length > 0;
  const renames = (turnOff ? on : off).map(sheet => ({
    sheet,
    from: sheet.getName(),
    to: turnOff ? "_" + sheet.getName() : sheet.getName().slice(1),
  }));

  const taken = new Set(sheets.map(s => s.getName().toLowerCase()));
  const problems: string[] = [];
  for (const r of renames) {
    if (taken.has(r.to.toLowerCase())) problems.push(`${r.from}: "${r.to}" already exists`);
    if (r.to.length > MAX_NAME_LENGTH) {
      problems.push(`${r.from}: "${r.to}" is longer than ${MAX_NAME_LENGTH} characters`);
    }
  }
  if (problems.length > 0) {
    throw new Error(`Nothing was renamed. Problems:\n${problems.join("\n")}`);
  }

  for (const r of renames) r.sheet.setName(r.to);
  console.log(`All ${on.length + off.length} map sheets are now ${turnOff ? "OFF" : "ON"}:\n`
    + workbook.getWorksheets().map(s => s.getName())
      .filter(n => n.toLowerCase().startsWith(turnOff ? OFF : ON)).join("\n"));
}
