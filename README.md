# pbip-context

A single `.cmd` file that turns a Power BI Project (PBIP / PBIR / TMDL) folder into one plain-text context file, so an AI assistant can read the whole project at once.

## Usage

1. Download `PBIP_Context.cmd`.
2. Put it in your Power BI project folder (the one containing `YourReport.pbip`).
3. Double-click it (or run `PBIP_Context.cmd /nopause` from a terminal).
4. Give the generated `PBIP_Context.txt` to your AI of choice.

## What it produces

`PBIP_Context.txt` contains:

1. **Data sources**: where every table's data comes from (see below).
2. A list of every included file.
3. The full contents of every text file, each preceded by a `FILE: relative\path` header.

**Data sources section.** For each semantic model it lists:

- **Parameters**: Power Query parameters and their saved values (e.g. `ServerName = "sql01"`).
- **Each table**: the file it's defined in, how it is loaded and its storage mode (Import, DirectQuery, Dual, Direct Lake), plus:
  - the connector and its arguments (e.g. `SQL Server / Azure SQL database -> Sql.Database(ServerName, "Sales")`, `Excel workbook via Local or network file -> Excel.Workbook(File.Contents("C:\Data\Budget.xlsx"))`, SharePoint, web/API, dataflows, Lakehouse, Snowflake, Databricks and more),
  - navigation steps (schema/table, sheet name),
  - which parameters, shared queries or other tables it is built from (followed through staging queries),
  - Enter Data tables, calculated (DAX) tables and the tables they use, field parameters, calculation groups,
  - incremental refresh policies.
- **Other Power Query queries**: shared and staging queries that are not loaded as their own table.
- **Reports**: whether each report uses the local semantic model or a live connection to a published one.

Example:

```
SEMANTIC MODEL: Sales.SemanticModel  (3 tables)
  PARAMETERS (Power Query parameters, values as saved in the project):
    ServerName = "sql01.contoso.com"

  TABLE: Sales
      Defined in: Sales.SemanticModel\definition\tables\Sales.tmdl
      Loaded by: Power Query (M); storage mode: Import - data is copied into the model on refresh
        Source: SQL Server / Azure SQL database -> Sql.Database(ServerName, "SalesDB")
        Navigation (object picked inside the source): Schema="dbo",Item="FactSales"
        Parameters used: ServerName = "sql01.contoso.com"
```

Passwords in connection strings are masked. Credentials, gateways and privacy levels aren't stored in project files, so they don't appear.

**Data is summarised, not dumped.** "Enter Data" tables (compressed in the TMDL/BIM) are decoded and described per column: columns with few distinct values (default 15 or fewer, e.g. Age) are listed in full with counts; high-cardinality columns (names, heights) show the distinct count, numeric min/max and a few samples. Change `MAXD` at the top of the script to adjust.

Included file types: `.pbip .pbir .pbism .pbidataset .pbivis .json .tmdl .bim .platform .dax .m .pq .md .txt .xml .yaml .yml`

Skipped: the `.pbi` cache folder, `.git`, `node_modules`, binary files (images, `.abf`), the output file and the script itself.

To include other file types, edit the `EXTS` line near the top of the script.

## Notes

- A single .cmd (it calls the built-in Windows PowerShell internally); no installs needed. Works on Windows 10/11.
- Only embedded Enter Data tables are summarised. Data loaded from external sources isn't in the project files; the data sources section tells you where it comes from instead.
- Large legacy `report.json` files can be very big; consider PBIR format (enhanced report format) for smaller, more AI-friendly output.
- Review the output before sharing: it may contain server names, queries or other details from your model.

## License

MIT
