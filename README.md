# AnonymizeWorkbook

Replace real names, addresses and IDs in an Excel workbook with realistic fake ones, and turn them back again when you need to.

It's a set of four [Office Scripts](https://learn.microsoft.com/office/dev/scripts/) driven by lookup sheets inside the workbook. [Faker](https://faker.readthedocs.io/), running through Python in Excel, makes up the replacements.

| customer_id | company_name | contact_name |
|---|---|---|
| ALFKI | Alfreds Futterkiste | Maria Anders |
| **UDAXGBRP** | **Rodriguez, Figueroa and Sanchez** | **Allison Hill** |

- **Consistent:** a value gets the same replacement everywhere, so lookups between sheets still work.
- **Reversible:** the lookup sheets are the key. Keep them and you can restore the real data. Delete them before you share the file.
- **All or nothing:** the anonymize and restore scripts check everything first. If there's a problem, they list it and change nothing.

## See it work: Northwind Traders

[`examples/northwind-master.xlsx`](examples/northwind-master.xlsx) is a small sales workbook built from Microsoft's Northwind sample data: customers, suppliers, employees, products, 830 orders and 2,155 order lines. Six lookup sheets cover the names, addresses, phone numbers and customer IDs.

### 1. The real report

Every name and total on the `report` sheet is a formula that reads the other sheets. The box at the bottom right adds up sales five different ways, mostly by matching on names and IDs. If anonymizing broke a link between sheets, it would say **BROKEN**.

![The sales report with real names](screenshots/1-report-before.png)

### 2. The key

`GenerateMaps` fills each lookup sheet with pairs. One sheet can serve many columns: `map_person` covers customer contacts, supplier contacts, employees, their managers, and the salesperson on every order.

![The map_person lookup sheet, filled in](screenshots/2-map-person.png)

### 3. Anonymize

Run `AnonymizeWorkbook` on a copy. It lists what it replaced in each of the 20 columns; here are the first eight.

![Output of the AnonymizeWorkbook script](screenshots/3-anonymize-output.png)

Same report, same formulas. The names are all different, but the numbers haven't moved and the five totals still agree:

![The same report with fake names and identical totals](screenshots/4-report-after.png)

[`examples/northwind-shared.xlsx`](examples/northwind-shared.xlsx) is the version you would send: anonymized, with the lookup sheets deleted.

### 4. Restore

Run `RestoreWorkbook` on the copy that still has its lookup sheets. All 6,235 values came back, and a check of every cell against the original (26,229 filled ones) found **no differences**.

### 5. When something is missing

Here a customer was renamed to one that isn't on the lookup sheet. The script names the problem and leaves the workbook alone:

![AnonymizeWorkbook refusing to run and listing the problem](screenshots/5-problem.png)

### Try it yourself

Download the master, add the scripts, then run `AnonymizeWorkbook` followed by `RestoreWorkbook`. The lookup sheets are already filled in, so you don't need Python in Excel.

> The master includes its lookup sheets only because Northwind is public sample data. Never publish yours: they are the key to the real names.

## Requirements

- Excel for Microsoft 365 with Office Scripts (the **Automate** tab)
- Python in Excel, only for `GenerateMaps`. You can also fill in the lookup sheets by hand.

## Scripts

| Script | What it does |
|---|---|
| `GenerateMaps.ts` | Fills the lookup sheets with unique fake values |
| `AnonymizeWorkbook.ts` | Replaces real values with fake ones |
| `RestoreWorkbook.ts` | Replaces fake values with the real ones |
| `ToggleMaps.ts` | Switches all lookup sheets on or off by renaming them |

To install one, open **Automate > New Script**, replace everything there with the contents of the `.ts` file, and save it under the same name.

## Setting up the lookup sheets

Add one sheet for each kind of value you want to hide, with a name that starts with `map_`:

| | A | B | C |
|---|---|---|---|
| **1** | `source_sheet` | customers | orders |
| **2** | `source_column` | company_name | ship_name |
| **3** | `faker_method` | company | |
| **4** | *original* | *anonymized* | |
| **5** | *(filled in for you)* | *(filled in for you)* | |

- Each column from B onwards is one source. Add as many as you need.
- `source_column` is the header text in row 1 of the source sheet.
- Row 4 is just for people to read. Pairs always start in row 5.
- Only sheets starting with `map_` are used. Rename one to `_map_...` to switch it off.

### Choosing a faker_method

| For | Method | Example |
|---|---|---|
| People | `name` | Allison Hill |
| Companies | `company` | Doyle Ltd |
| Addresses | `street_address` | 43321 Brittany Bypass |
| Phone numbers | `phone_number` | 538.990.8386 |
| Products, projects | `catch_phrase` | Sharable bifurcated algorithm |
| Sites, short project names | `street_name` | Brittany Bypass |
| IDs | `swift8` | UDAXGBRP |

Avoid `lexify` and `bothify` for IDs: they mix upper and lower case, which Excel lookups ignore. Avoid `numerify` and `hexify` too, because Excel can turn all-digit values into numbers and drop leading zeros.

## Usage

### 1. Build the key, in your master workbook

1. Run `GenerateMaps`. It writes a `=PY` cell on each lookup sheet.
2. Wait for the values to appear.
3. Run `GenerateMaps` again to freeze them as plain values.
4. Save.

If the data gets new values later, repeat these steps. Only the missing values are added, and existing pairs never change.

### 2. Anonymize a copy

1. Save a copy of the master and open it.
2. Run `AnonymizeWorkbook`.
3. **Delete every lookup sheet**, then save and share.

### 3. Restore, if you need to

1. Open an anonymized copy that still has its lookup sheets. If you deleted them, copy them back in from the master.
2. If they're named `_map_...`, run `ToggleMaps` to switch them on.
3. Run `RestoreWorkbook`.

## Limitations

- **Unlisted columns stay real.** Phone numbers, postal codes, dates or amounts can still identify someone.
- **Only whole cells are replaced.** Names inside longer text, comments, formulas, charts, pivot tables or file properties are not touched.
- **Spelling variants count as different values**, so each one gets its own replacement.
- **Source columns can't contain formulas.** Convert them to values first.
- **`GenerateMaps` uses the cloud.** Python in Excel runs on Microsoft's servers, so the source columns are sent there.
- This is pseudonymization, not a guarantee of anonymity. Check the result before sharing anything sensitive.

## Tested with

The Northwind example above, in Excel for Microsoft 365: seven sheets, six lookup sheets, 675 pairs and 6,235 replaced values, restored with no differences in any cell.

## Credits

Vibe coded with [Claude](https://claude.com/claude-code) (Opus 5.6, in Claude Code). Claude wrote the scripts and this README. A human came up with the lookup sheet design, steered it, and ran it all in real Excel.

The example data comes from [Northwind](https://github.com/microsoft/sql-server-samples/tree/master/samples/databases/northwind-pubs), Microsoft's sample database, by way of a PostgreSQL port by Ramiro Estigarribia Canese. It was trimmed to seven sheets, and the name and address on each order were set to match the customer list.

## License

[MIT](LICENSE)
