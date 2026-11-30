// =====================================================================
//  SEWING DASHBOARD – POWER QUERY (M)
//  Source: SEWING_REPORT.xlsx  (sheets: DATA/Table1, Order sheet, Base (2))
//  One block per query. Create each as a Blank Query > Advanced Editor,
//  name it exactly as in the header line.
//  Load to model:  FactSewing, DimPO, FactPlan, FactPOStatus, DimDate, DimLine, MapColour, Assets, GarmentGeo, DQ_Log
//  Connection only: pFilePath, pAssetFolder, fnPromoteAt, srcBook
// =====================================================================


// ---------------------------------------------------------------------
// pFilePath   (Manage Parameters > New, Type = Text)  – or paste below
// ---------------------------------------------------------------------
"C:\Data\SEWING_REPORT.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]


// ---------------------------------------------------------------------
// pAssetFolder  (Text parameter) – folder holding the files from /assets
// ---------------------------------------------------------------------
"C:\Data\SewingAssets" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]


// ---------------------------------------------------------------------
// srcBook
// ---------------------------------------------------------------------
let
    Source = Excel.Workbook(File.Contents(pFilePath), null, true)
in
    Source


// ---------------------------------------------------------------------
// fnPromoteAt  – finds the header row by a known header text, so the
//                query survives rows/columns being inserted above it
// ---------------------------------------------------------------------
(tbl as table, headerText as text) as table =>
let
    Rows      = Table.ToRows(tbl),
    HdrPos    = List.PositionOf(
                    List.Transform(Rows, each List.Contains(List.Transform(_, (v) => Text.Trim(Text.From(v ?? ""))), headerText)),
                    true),
    Skipped   = Table.Skip(tbl, HdrPos),
    Promoted  = Table.PromoteHeaders(Skipped, [PromoteAllScalars = true]),
    // trim header names ("TOP " / " TODAY" style issues)
    CleanHdr  = Table.TransformColumnNames(Promoted, Text.Trim),
    // drop fully blank helper columns (Column1, Column2 ...)
    KeepCols  = List.Select(Table.ColumnNames(CleanHdr), each not Text.StartsWith(_, "Column")),
    Result    = Table.SelectColumns(CleanHdr, KeepCols)
in
    Result


// ---------------------------------------------------------------------
// MapColour   – maintained mapping table (load Colour_Map.csv into the
//               workbook as an Excel Table named tblColourMap, or point
//               to the CSV). Raw -> Std. Unmapped colours fall through.
// ---------------------------------------------------------------------
let
    Source  = Csv.Document(File.Contents(Text.BeforeDelimiter(pFilePath, "\", {0, RelativePosition.FromEnd}) & "\Colour_Map.csv"),
                           [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Hdr     = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Keep    = Table.SelectColumns(Hdr, {"Raw_Colour", "Std_Colour", "Needs_Verify"}),
    // join key = normalised raw text (trim + collapse spaces + upper)
    AddKey  = Table.AddColumn(Keep, "ColourKey",
                each Text.Upper(Text.Combine(List.Select(Text.Split(Text.Trim([Raw_Colour]), " "), (s) => s <> ""), " ")), type text),
    Dedup   = Table.Distinct(AddKey, {"ColourKey"}),
    Result  = Table.SelectColumns(Dedup, {"ColourKey", "Std_Colour", "Needs_Verify"})
in
    Result


// ---------------------------------------------------------------------
// FactSewing  – daily line-wise sewing output (grain: Date x Line x PO x Style x Colour)
// ---------------------------------------------------------------------
let
    Source     = srcBook{[Item = "Table1", Kind = "Table"]}[Data],
    Keep       = Table.SelectColumns(Source,
                    {"DATE", "BUYER", "Style Group", "STYLE", "COLOUR", "P O NO.", "LINE NO", "SHIFT A", "SHIFT B", "QTY.", "PR NO"},
                    MissingField.UseNull),
    Renamed    = Table.RenameColumns(Keep, {
                    {"DATE", "Date"}, {"BUYER", "Buyer"}, {"Style Group", "StyleGroup_Raw"}, {"STYLE", "Style_Raw"},
                    {"COLOUR", "Colour_Raw"}, {"P O NO.", "PO_Raw"}, {"LINE NO", "Line"}, {"SHIFT A", "ShiftA"},
                    {"SHIFT B", "ShiftB"}, {"QTY.", "Qty_Sheet"}, {"PR NO", "PR_No"}}),
    // Table1 carries ~2,400 pre-formatted blank rows -> drop on Date
    NonBlank   = Table.SelectRows(Renamed, each [Date] <> null and [Line] <> null),
    Typed      = Table.TransformColumnTypes(NonBlank, {
                    {"Date", type date}, {"Line", Int64.Type}, {"ShiftA", type number}, {"ShiftB", type number},
                    {"Qty_Sheet", type number}, {"Style_Raw", type text}, {"PR_No", type text}}),
    // PO as text key; avoids 4.525E+09 float issues
    PO         = Table.AddColumn(Typed, "PO", each fnMaskPO(Text.From(Number.RoundDown(Number.From([PO_Raw])))), type text),
    Grp        = Table.AddColumn(PO, "StyleGroup", each Text.Upper(Text.Trim([StyleGroup_Raw] ?? "")), type text),
    // recompute qty from shifts – sheet QTY. is a formula, recomputing guards against overwritten cells
    Qty        = Table.AddColumn(Grp, "Qty", each List.Sum({[ShiftA] ?? 0, [ShiftB] ?? 0}), type number),
    QtyCheck   = Table.AddColumn(Qty, "DQ_QtyMismatch", each [Qty] <> ([Qty_Sheet] ?? 0), type logical),
    // Style: "1301(TP GY)" -> base "1301", variant "TP GY"
    StyleBase  = Table.AddColumn(QtyCheck, "StyleBase",
                    each Text.Upper(Text.Trim(Text.BeforeDelimiter([Style_Raw], "("))), type text),
    StyleVar   = Table.AddColumn(StyleBase, "StyleVariant",
                    each Text.Upper(Text.Trim(Text.BetweenDelimiters([Style_Raw], "(", ")"))), type text),
    ColourKey  = Table.AddColumn(StyleVar, "ColourKey",
                    each Text.Upper(Text.Combine(List.Select(Text.Split(Text.Trim([Colour_Raw] ?? ""), " "), (s) => s <> ""), " ")), type text),
    MergeCol   = Table.NestedJoin(ColourKey, {"ColourKey"}, MapColour, {"ColourKey"}, "m", JoinKind.LeftOuter),
    ExpandCol  = Table.ExpandTableColumn(MergeCol, "m", {"Std_Colour"}),
    Colour     = Table.AddColumn(ExpandCol, "Colour", each [Std_Colour] ?? [ColourKey], type text),
    // relationship key to DimPO (PO alone is NOT unique: KT10 POs carry TOP + BOTTOM)
    POKey      = Table.AddColumn(Colour, "POKey", each [PO] & "|" & [StyleGroup], type text),
    LineDayKey = Table.AddColumn(POKey, "LineDayKey", each Date.ToText([Date], "yyyyMMdd") & "|" & Text.From([Line]), type text),
    Final      = Table.SelectColumns(LineDayKey, {
                    "Date", "Line", "LineDayKey", "POKey", "PO", "Buyer", "StyleGroup", "Style_Raw", "StyleBase",
                    "StyleVariant", "Colour_Raw", "ColourKey", "Colour", "ShiftA", "ShiftB", "Qty", "Qty_Sheet", "DQ_QtyMismatch", "PR_No"})
in
    Final


// ---------------------------------------------------------------------
// DimPO  – PO master from 'Order sheet'  (grain: PO x Group)
// ---------------------------------------------------------------------
let
    Source     = srcBook{[Item = "Order sheet", Kind = "Sheet"]}[Data],
    Promoted   = fnPromoteAt(Source, "Purch.Doc."),
    Keep       = Table.SelectColumns(Promoted,
                    {"Purch.Doc.", "Style", "Material", "GROUP", "Doc. Date", "Del. Date", "Ex-Factory", "Delivery Flow", "Sch. Qty in Pcs"}),
    // 'TBA' POs and blank tail rows are excluded (logged in DQ_Log)
    ValidPO    = Table.SelectRows(Keep, each (try Number.From([#"Purch.Doc."]) otherwise null) <> null),
    PO         = Table.AddColumn(ValidPO, "PO", each fnMaskPO(Text.From(Number.RoundDown(Number.From([#"Purch.Doc."])))), type text),
    Grp        = Table.AddColumn(PO, "StyleGroup", each Text.Upper(Text.Trim(Text.From([GROUP] ?? ""))), type text),
    Dates      = Table.TransformColumns(Grp, {
                    {"Doc. Date",  each try Date.From(_) otherwise null, type date},
                    {"Del. Date",  each try Date.From(_) otherwise null, type date},
                    {"Ex-Factory", each try Date.From(_) otherwise null, type date}}),
    Qty        = Table.TransformColumnTypes(Dates, {{"Sch. Qty in Pcs", Int64.Type}, {"Style", type text}, {"Material", type text}, {"Delivery Flow", type text}}),
    POKey      = Table.AddColumn(Qty, "POKey", each [PO] & "|" & [StyleGroup], type text),
    // one row per key; if a PO|Group repeats (multiple materials), qty is summed
    Grouped    = Table.Group(POKey, {"POKey", "PO", "StyleGroup"}, {
                    {"Style",        each Text.Combine(List.Distinct([Style]), ", "), type text},
                    {"Material",     each Text.Combine(List.Distinct([Material]), ", "), type text},
                    {"DocDate",      each List.Min([#"Doc. Date"]), type date},
                    {"DeliveryDate", each List.Max([#"Del. Date"]), type date},
                    {"ExFactory",    each List.Max([#"Ex-Factory"]), type date},
                    {"DelFlow",      each List.First([#"Delivery Flow"]), type text},
                    {"OrderQty",     each List.Sum([#"Sch. Qty in Pcs"]), Int64.Type},
                    {"SrcRows",      each Table.RowCount(_), Int64.Type}}),
    // add any PO|Group present in production but missing from the master (keeps RI intact, flagged)
    Orphans    = Table.SelectRows(
                    Table.Distinct(Table.SelectColumns(FactSewing, {"POKey", "PO", "StyleGroup"})),
                    each not List.Contains(Grouped[POKey], [POKey])),
    OrphansFlg = Table.AddColumn(Orphans, "IsOrphan", each true, type logical),
    MainFlg    = Table.AddColumn(Grouped, "IsOrphan", each false, type logical),
    Combined   = Table.Combine({MainFlg, OrphansFlg}),
    DelMonth   = Table.AddColumn(Combined, "ExFactoryMonth", each if [ExFactory] = null then null else Date.StartOfMonth([ExFactory]), type date),
    // Garment = the 8 product lines on the dashboard (KT10 TOP/BOTTOM sets fold into the thermal lines)
    Garment    = Table.AddColumn(DelMonth, "Garment", each
                    if [StyleGroup] = "TOP" then "THERMAL TOP"
                    else if [StyleGroup] = "BOTTOM" then "THERMAL BOTTOM"
                    else [StyleGroup], type text),
    // StyleBase = "1301(TP GY)" -> "1301" ; first style when a PO|Group carries several
    StyleBase  = Table.AddColumn(Garment, "StyleBase", each
                    let st = Text.Trim(Text.BeforeDelimiter([Style] ?? "", ","))
                    in  if st = "" then "UNMAPPED" else Text.Upper(Text.Trim(Text.BeforeDelimiter(st, "("))), type text)
in
    StyleBase


// ---------------------------------------------------------------------
// FactPOStatus – PO lifecycle from 'Base (2)' (Cut / Stitch / GRN / Pending)
// ---------------------------------------------------------------------
let
    Source     = srcBook{[Item = "Base (2)", Kind = "Sheet"]}[Data],
    Promoted   = fnPromoteAt(Source, "Purch.Doc."),
    Keep       = Table.SelectColumns(Promoted, {
                    "Vendor", "Style", "Material", "Purch.Doc.", "Doc. Date", "Del. Date", "Delivery Flow",
                    "Sch. Qty in Pcs", "Cut Qty", "Stitch Qty", "GRN", "In-Transit", "RFD", "RFI", "Final Status", "Status//Remarks"}),
    ValidPO    = Table.SelectRows(Keep, each (try Number.From([#"Purch.Doc."]) otherwise null) <> null),
    PO         = Table.AddColumn(ValidPO, "PO", each fnMaskPO(Text.From(Number.RoundDown(Number.From([#"Purch.Doc."])))), type text),
    // 'X' placeholders in Cut/Stitch -> null (not zero)
    Nums       = Table.TransformColumns(PO, {
                    {"Sch. Qty in Pcs", each try Number.From(_) otherwise null, type number},
                    {"Cut Qty",         each try Number.From(_) otherwise null, type number},
                    {"Stitch Qty",      each try Number.From(_) otherwise null, type number},
                    {"GRN",             each try Number.From(_) otherwise 0, type number},
                    {"In-Transit",      each try Number.From(_) otherwise 0, type number},
                    {"RFD",             each try Number.From(_) otherwise 0, type number},
                    {"RFI",             each try Number.From(_) otherwise 0, type number},
                    {"Doc. Date",       each try Date.From(_) otherwise null, type date},
                    {"Del. Date",       each try Date.From(_) otherwise null, type date}}),
    Status     = Table.TransformColumns(Nums, {{"Final Status", each Text.Proper(Text.Trim(Text.From(_ ?? ""))), type text}}),
    // Pending recomputed = Sch - (GRN + InTransit + RFD + RFI)   (same as sheet formula)
    Pending    = Table.AddColumn(Status, "Pending", each [#"Sch. Qty in Pcs"] - ([GRN] + [#"In-Transit"] + [RFD] + [RFI]), type number),
    // Remarks column mixes dates and text -> keep as text
    Remarks    = Table.TransformColumns(Pending, {{"Status//Remarks", each if _ = null then null else Text.From(_), type text}}),
    Renamed    = Table.RenameColumns(Remarks, {
                    {"Sch. Qty in Pcs", "SchQty"}, {"Cut Qty", "CutQty"}, {"Stitch Qty", "StitchQty"}, {"In-Transit", "InTransit"},
                    {"Final Status", "FinalStatus"}, {"Status//Remarks", "Remarks"}, {"Delivery Flow", "DelFlowSeason"},
                    {"Doc. Date", "DocDate"}, {"Del. Date", "DeliveryDate"}}),
    Final      = Table.RemoveColumns(Renamed, {"Purch.Doc."})
in
    Final


// ---------------------------------------------------------------------
// DimDate
// ---------------------------------------------------------------------
let
    MinD    = List.Min({List.Min(FactSewing[Date]), List.Min(List.RemoveNulls(DimPO[ExFactory]))}),
    MaxD    = List.Max({List.Max(FactSewing[Date]), List.Max(List.RemoveNulls(DimPO[ExFactory]))}),
    StartD  = Date.StartOfMonth(MinD),
    EndD    = Date.EndOfMonth(MaxD),
    Dates   = List.Dates(StartD, Duration.Days(EndD - StartD) + 1, #duration(1, 0, 0, 0)),
    T       = Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}),
    Typed   = Table.TransformColumnTypes(T, {{"Date", type date}}),
    AddCols = Table.AddColumn(Typed, "Year", each Date.Year([Date]), Int64.Type),
    M1      = Table.AddColumn(AddCols, "MonthNo", each Date.Month([Date]), Int64.Type),
    M2      = Table.AddColumn(M1, "Month", each Text.Upper(Date.ToText([Date], "MMM-yy")), type text),   // matches sheet "MAR-26"
    M3      = Table.AddColumn(M2, "MonthSort", each Date.Year([Date]) * 100 + Date.Month([Date]), Int64.Type),
    W1      = Table.AddColumn(M3, "WeekStart", each Date.StartOfWeek([Date], Day.Monday), type date),
    D1      = Table.AddColumn(W1, "Day", each Date.Day([Date]), Int64.Type),
    D2      = Table.AddColumn(D1, "DayName", each Date.ToText([Date], "ddd"), type text),
    D3      = Table.AddColumn(D2, "DayOfWeekNo", each Date.DayOfWeek([Date], Day.Monday) + 1, Int64.Type),
    ProdDays = List.Buffer(List.Distinct(FactSewing[Date])),
    FirstP   = List.Min(ProdDays),
    LastP    = List.Max(ProdDays),
    WD      = Table.AddColumn(D3, "IsProductionDay", each List.Contains(ProdDays, [Date]), type logical),
    // chart window: first to last production date
    InRange = Table.AddColumn(WD, "InProductionRange", each [Date] >= FirstP and [Date] <= LastP, type logical)
in
    InRange


// ---------------------------------------------------------------------
// DimLine  – extend with Floor / Unit / Operators / SAM-capacity when available
// ---------------------------------------------------------------------
let
    Lines   = List.Sort(List.Distinct(FactSewing[Line])),
    T       = Table.FromList(Lines, Splitter.SplitByNothing(), {"Line"}),
    Typed   = Table.TransformColumnTypes(T, {{"Line", Int64.Type}}),
    Label   = Table.AddColumn(Typed, "LineName", each "L" & Text.PadStart(Text.From([Line]), 2, "0"), type text),
    // 4 x 7 grid for the line-load matrix
    GridRow = Table.AddColumn(Label, "GridRow", each Number.RoundUp([Line] / 7), Int64.Type),
    GridCol = Table.AddColumn(GridRow, "GridCol", each Number.Mod([Line] - 1, 7) + 1, Int64.Type)
in
    GridCol


// ---------------------------------------------------------------------
// DQ_Log  – audit table, one row per issue type (load + show on DQ page)
// ---------------------------------------------------------------------
let
    OrdSrc      = fnPromoteAt(srcBook{[Item = "Order sheet", Kind = "Sheet"]}[Data], "Purch.Doc."),
    TBA         = Table.RowCount(Table.SelectRows(OrdSrc, each [#"Purch.Doc."] <> null and (try Number.From([#"Purch.Doc."]) otherwise null) = null)),
    DupPO       = Table.RowCount(Table.SelectRows(Table.Group(DimPO, {"PO"}, {{"n", each Table.RowCount(_)}}), each [n] > 1)),
    Orph        = Table.RowCount(Table.SelectRows(DimPO, each [IsOrphan])),
    QtyMis      = Table.RowCount(Table.SelectRows(FactSewing, each [DQ_QtyMismatch])),
    ColUnmapped = Table.RowCount(Table.SelectRows(Table.Distinct(Table.SelectColumns(FactSewing, {"ColourKey"})),
                    each not List.Contains(MapColour[ColourKey], [ColourKey]))),
    ColRaw      = List.Count(List.Distinct(FactSewing[Colour_Raw])),
    ColStd      = List.Count(List.Distinct(FactSewing[Colour])),
    PRNo        = Table.RowCount(Table.SelectRows(FactSewing, each [PR_No] <> null)),
    Rows        = {
        {"Order sheet", "PO = 'TBA' (excluded from DimPO)", TBA},
        {"Order sheet", "PO repeated across groups (KT10 TOP/BOTTOM) -> key PO|Group", DupPO},
        {"DATA", "PO|Group in production but not in Order sheet (orphan)", Orph},
        {"DATA", "QTY. <> Shift A + Shift B", QtyMis},
        {"DATA", "Colour values not in MapColour", ColUnmapped},
        {"DATA", "Raw colour variants -> standard colours", Text.From(ColRaw) & " -> " & Text.From(ColStd)},
        {"DATA", "PR NO populated (inconsistent use: line nos / POs / 'M3')", PRNo}},
    Result      = #table(type table [Source = text, Check = text, Count = any], Rows)
in
    Result



// ---------------------------------------------------------------------
// FactPlan  – derived sewing plan (grain: POKey x Date)
//   Order qty spread evenly Mon–Sat from the PO's first sewing day to its
//   ex-factory date (Order sheet). Replace with the PPC plan when available:
//   keep the same three columns and nothing downstream changes.
// ---------------------------------------------------------------------
let
    Starts   = Table.Group(FactSewing, {"POKey"}, {{"FirstSew", each List.Min([Date]), type date}}),
    Joined   = Table.NestedJoin(Starts, {"POKey"}, DimPO, {"POKey"}, "po", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "po", {"ExFactory", "OrderQty"}),
    Valid    = Table.SelectRows(Expanded, each [OrderQty] <> null and [OrderQty] > 0),
    Days     = Table.AddColumn(Valid, "PlanDays", each
                  let s   = [FirstSew],
                      e   = if [ExFactory] = null or [ExFactory] < s then s else [ExFactory],
                      all = List.Dates(s, Duration.Days(e - s) + 1, #duration(1, 0, 0, 0)),
                      wd  = List.Select(all, (d) => Date.DayOfWeek(d, Day.Monday) < 6)
                  in  if List.IsEmpty(wd) then {s} else wd),
    PerDay   = Table.AddColumn(Days, "PlanQty", each [OrderQty] / List.Count([PlanDays]), type number),
    Exploded = Table.ExpandListColumn(Table.SelectColumns(PerDay, {"POKey", "PlanDays", "PlanQty"}), "PlanDays"),
    Renamed  = Table.RenameColumns(Exploded, {{"PlanDays", "Date"}}),
    Typed    = Table.TransformColumnTypes(Renamed, {{"Date", type date}, {"PlanQty", type number}})
in
    Typed


// ---------------------------------------------------------------------
// Assets  – images as base64 data URIs, split into 30,000-char chunks
//   (Power BI truncates a text cell at 32,766 chars; DAX re-joins chunks)
// ---------------------------------------------------------------------
let
    Source   = Folder.Files(pAssetFolder),
    Images   = Table.SelectRows(Source, each List.Contains({".png", ".webp", ".jpg", ".jpeg"}, Text.Lower([Extension]))),
    Uri      = Table.AddColumn(Images, "Uri", each
                  let ext  = Text.Lower(Text.AfterDelimiter([Extension], ".")),
                      mime = if ext = "jpg" then "jpeg" else ext
                  in  "data:image/" & mime & ";base64," & Binary.ToText([Content], BinaryEncoding.Base64), type text),
    Asset    = Table.AddColumn(Uri, "Asset", each Text.Lower(Text.BeforeDelimiter([Name], ".", {0, RelativePosition.FromEnd})), type text),
    Parts    = Table.AddColumn(Asset, "Parts", each
                  let u = [Uri], n = Number.RoundUp(Text.Length(u) / 30000)
                  in  List.Transform({0 .. n - 1}, (i) => [Chunk = i, Text = Text.Middle(u, i * 30000, 30000)])),
    Slim     = Table.SelectColumns(Parts, {"Asset", "Parts"}),
    Rows     = Table.ExpandListColumn(Slim, "Parts"),
    Cols     = Table.ExpandRecordColumn(Rows, "Parts", {"Chunk", "Text"}),
    Typed    = Table.TransformColumnTypes(Cols, {{"Chunk", Int64.Type}, {"Text", type text}})
in
    Typed


// ---------------------------------------------------------------------
// GarmentGeo – where each garment hangs on the rack (wardrobe.webp)
//   Coordinates are in the rack picture's own space: 1536 x 1024 units
//   (the file itself is 960 px wide; the SVG scales it to this box)
// ---------------------------------------------------------------------
let
    Source = #table(
        type table [Garment = text, Sort = Int64.Type, X = number, Y = number, W = number, H = number, Stem = text],
        {
            {"TRUNK", 1, 246, 213, 138, 112, "trunk"},
            {"PANTY", 2, 381, 214, 124, 99, "panty"},
            {"VEST", 3, 500, 206, 122, 259, "vest"},
            {"BRIEF", 4, 620, 214, 127, 112, "brief"},
            {"THERMAL TOP", 5, 736, 201, 180, 283, "thermal_top"},
            {"THERMAL BOTTOM", 6, 908, 212, 118, 390, "thermal_bottom"},
            {"PAYJAMA", 7, 1018, 214, 148, 392, "payjama"},
            {"SHORTS", 8, 1152, 213, 153, 144, "shorts"}
        }),
    // asset names (lower-case file stems in pAssetFolder)
    Img   = Table.AddColumn(Source, "ImgAsset",   each "g_" & [Stem], type text),
    Mask  = Table.AddColumn(Img,    "MaskAsset",  each "m_" & [Stem], type text),
    Thumb = Table.AddColumn(Mask,   "ThumbAsset", each "t_" & [Stem], type text),
    Label = Table.AddColumn(Thumb,  "Label",      each Text.Proper([Garment]), type text)
in
    Label

// ---------------- PO masking (connection-only) ----------------
// MapPO
MapPO = let
    // private mapping file next to the workbook: RealPO -> MaskedPO (keep it out of anything you share)
    Folder = Text.BeforeDelimiter(pFilePath, "\", {0, RelativePosition.FromEnd}),
    Src    = Csv.Document(File.Contents(Folder & "\PO_Map.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Hdr    = Table.PromoteHeaders(Src, [PromoteAllScalars = true]),
    Typed  = Table.TransformColumnTypes(Hdr, {{"RealPO", type text}, {"MaskedPO", type text}}),
    Rec    = Record.FromList(Typed[MaskedPO], Typed[RealPO])
in
    Rec

// fnMaskPO
fnMaskPO = (po as nullable text) as nullable text =>
    if po = null or po = "" then po
    else Record.FieldOrDefault(MapPO, po,
        // fallback for a PO missing from PO_Map.csv: still masked (prefix 49), flagged in DQ_Log
        "49" & Text.PadStart(Text.From(Number.Mod(Number.From(po) * 48271, 99999989)), 8, "0"))

// fnMaskText
fnMaskText = (t as nullable text) as nullable text =>
    if t = null then null
    else List.Accumulate(
        List.Distinct(List.Select(Text.SplitAny(t, " -/,.:;()#|"), each Record.HasFields(MapPO, _))),
        t, (s, tok) => Text.Replace(s, tok, Record.Field(MapPO, tok)))
