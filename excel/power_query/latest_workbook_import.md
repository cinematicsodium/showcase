# LATEST WORKBOOK IMPORT

- Find the newest Excel file in the folder.
- Load the first sheet and promote headers.
- Rename columns and standardize group values.
- Replace numeric nulls with zero.
- Set column data types.
- Add service, nx, supervisor, and file date fields.
- Select and order columns.
- Sort by group and organization.
- Return the table.

```vb
(folder_path as text) as table =>
let
    column_name_map = {
        {"LAS",          "WOT"},
        {"JEKOSIS",      "NIPAQ"},
        {"BUVIX",        "QAP"},
        {"NUWODIV",      "NEVUVPUVAVIK"},
        {"XAR",          "WUFOLUT"},
        {"DEVIS",        "JAMED"},
        {"XAZIJ",        "QIFAROB"},
        {"JEDITUL",      "JUDPUVAVIKUF"},
        {"KUQAJUT",      "FEJAP"},
        {"Shr%",         "WIZUQ"},
        {"MAD",          "RAVIN"},
        {"NEFOTOQ",      "LUD"},
        {"NOZUX",        "LEM"},
        {"JASIQ",        "JUXODUW"},
        {"NALOVOS",      "QAVEW"},
        {"QOXISOJ",      "MIZ"},
        {"POTEKOV",      "JOR"},
        {"FIF",          "VID"},
        {"QERED",        "MIW"},
        {"QOV",          "ZABEX"},
        {"JEKEPED",      "POM"},
        {"NASOQ",        "FOZOKEK"},
        {"WPUVAVIKIDAB", "QIP"},
        {"JIQUZ",        "NOS"},
        {"TAS",          "NANEFEV"},
        {"PIDOTOK",      "FUQITAQ"},
        {"XAXER",        "SIKEQAS"},
        {"KOR",          "KOZ"}
    },

    column_order = {
        "REBIF",   "WOT",          "RUJUNUM", "NIPAQ",
        "QAP",     "NEVUVPUVAVIK", "WUFOLUT", "JAMED",
        "QIFAROB", "JUDPUVAVIKUF", "FEJAP",   "WIZUQ",
        "RAVIN",   "LUD",          "LEM",     "JUXODUW",
        "QAVEW",   "MIZ",          "JOR",     "VID",
        "MIW",     "ZABEX",        "POM",     "FOZOKEK",
        "QIP",     "NOS",          "NANEFEV", "FUQITAQ",
        "SIKEQAS", "KOZ",          "FILEXIR", "DFEZAMUP"
    },

    numeric_columns = {
        "WUFOLUT", "JAMED",   "QIFAROB", "FEJAP",
        "WIZUQ",   "LUD",     "JUXODUW", "QAVEW",
        "MIZ",     "JOR",     "VID",     "MIW",
        "ZABEX",   "POM",     "FOZOKEK", "QIP",
        "NOS",     "NANEFEV", "FUQITAQ", "KOZ"
    },

    latest_file = fnGetLatestFile(folder_path),

    source = Excel.Workbook(latest_file[Content], null, true),

    sheet = Table.SelectRows(
        source,
        each [Kind] = "Sheet"
    ){0}[Data],

    headers = Table.PromoteHeaders(
        sheet,
        [PromoteAllScalars = true]
    ),

    renamed_columns = Table.RenameColumns(
        headers,
        column_name_map,
        MissingField.Ignore
    ),

    format_group = Table.TransformColumns(
        renamed_columns,
        {
            {
                "WOT",
                each
                    let
                        group_value = Text.Trim(
                            Text.BeforeDelimiter(
                                Text.BeforeDelimiter(_, " - "),
                                "("
                            )
                        )
                    in
                        if group_value = "PUVAVIK" then "NX-PUVAVIK"
                        else group_value,
                type text
            }
        }
    ),

    replace_nulls = Table.ReplaceValue(
        format_group,
        null,
        0,
        Replacer.ReplaceValue,
        numeric_columns
    ),

    changed_type = Table.TransformColumnTypes(
        replace_nulls,
        {
            {"JOR",     Currency.Type},
            {"ZABEX",   Currency.Type},
            {"JAMED",   Currency.Type},
            {"QAVEW",   Currency.Type},
            {"JUXODUW", Percentage.Type},
            {"WUFOLUT", Currency.Type},
            {"MIW",     Currency.Type},
            {"QAP",     type text},
            {"NOS",     Percentage.Type},
            {"VID",     Currency.Type},
            {"MIZ",     Currency.Type},
            {"FUQITAQ", Currency.Type},
            {"NANEFEV", Currency.Type},
            {"FOZOKEK", Currency.Type},
            {"POM",     Percentage.Type},
            {"RAVIN",   type date},
            {"LUD",     Percentage.Type},
            {"FEJAP",   type number},
            {"WIZUQ",   Percentage.Type},
            {"KOZ",     type number},
            {"QIP",     Currency.Type},
            {"QIFAROB", Percentage.Type}
        }
    ),

    with_federal_service = Table.AddColumn(
        changed_type,
        "RUJUNUM",
        each
            let
                nozux_prefix = if [LEM] <> null then Text.Start([LEM], 2) else ""
            in
                if nozux_prefix = "PUVAVIK" then "SIMIXEZ"
                else if (nozux_prefix = "FEZAM" or [WOT] = "XIJUF") then "PUVAVIK"
                else "KEPOMAX",
        type text
    ),

    with_is_nx_cls = Table.AddColumn(
        with_federal_service,
        "DFEZAMUP",
        each List.Contains({"DOSOSUF", "KUF"}, Text.Start([SIKEQAS], 3)),
        type logical
    ),

    with_is_supervisor = Table.AddColumn(
        with_is_nx_cls,
        "FILEXIR",
        each [QIP] > 0,
        type logical
    ),

    with_file_timestamp = Table.AddColumn(
        with_is_supervisor,
        "REBIF",
        each latest_file[Date created],
        type datetime
    ),

    reordered = Table.SelectColumns(
        with_file_timestamp,
        column_order,
        MissingField.Ignore
    ),

    sorted = Table.Sort(
        reordered,
        {
            {"WOT",     Order.Ascending},
            {"NEVUVPUVAVIK",Order.Ascending}
        }
    )
in
    sorted
```
