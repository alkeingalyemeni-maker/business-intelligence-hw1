let
  Source = Excel.Workbook(File.Contents("C:\Users\Lenovo-PC2\Desktop\hw.business Intelligence\vgsales_dirty.xlsx"), null, true),
  #"Navigation 1" = Source{[Item = "vgsales", Kind = "Sheet"]}[Data],
  #"Promoted headers" = Table.PromoteHeaders(#"Navigation 1", [PromoteAllScalars = true]),
  #"Removed blank rows" = Table.SelectRows(#"Promoted headers", each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null}))),
  #"Removed duplicates" = Table.Distinct(#"Removed blank rows", {"Rank"}),
  #"Sorted rows" = Table.Sort(#"Removed duplicates", {{"Rank", Order.Ascending}}),
  #"Changed column type" = Table.TransformColumnTypes(#"Sorted rows", {{"Name", type text}, {"Platform", type text}, {"Genre", type text}, {"Publisher", type text}, {"NA_Sales", type text}, {"EU_Sales", type text}, {"JP_Sales", type text}, {"Other_Sales", type text}, {"Global_Sales", type text}}),
  #"Replaced value" = Table.ReplaceValue(#"Changed column type", ",", ".", Replacer.ReplaceText, {"NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales", "Global_Sales"}),
  #"Changed column type with locale" = Table.TransformColumnTypes(#"Replaced value", {{"NA_Sales", type number}, {"EU_Sales", type number}, {"JP_Sales", type number}, {"Other_Sales", type number}, {"Global_Sales", type number}}, "en-US"),
  #"Trimmed text" = Table.TransformColumns(#"Changed column type with locale", {{"Publisher", each Text.Trim(_), type nullable text}, {"Genre", each Text.Trim(_), type nullable text}, {"Platform", each Text.Trim(_), type nullable text}, {"Name", each Text.Trim(_), type nullable text}}),
  #"Replaced value 1" = Table.ReplaceValue(#"Trimmed text", "  ", " ", Replacer.ReplaceText, {"Name"}),
  #"Capitalized each word" = Table.TransformColumns(#"Replaced value 1", {{"Name", each Text.Proper(_), type nullable text}}),
  #"Uppercased text" = Table.TransformColumns(#"Capitalized each word", {{"Platform", each Text.Upper(_), type nullable text}}),
  #"Capitalized each word 1" = Table.TransformColumns(#"Uppercased text", {{"Genre", each Text.Proper(_), type nullable text}}),
  #"Capitalized each word 2" = Table.TransformColumns(#"Capitalized each word 1", {{"Publisher", each Text.Proper(_), type nullable text}}),
  #"Replaced value 2" = Table.ReplaceValue(#"Capitalized each word 2", "Ea", "Electronic Arts", Replacer.ReplaceValue, {"Publisher"}),
  #"Replaced value 3" = Table.ReplaceValue(#"Replaced value 2", "Nintendo Co.", "Nintendo", Replacer.ReplaceValue, {"Publisher"}),
  #"Added custom" = Table.AddColumn(#"Replaced value 3", "Year_Custom", each let
  v = [Year],
  t = if v is text then Text.Trim(v) else null,
  d = if t = null then "" else Text.Select(t, {"0".."9"}),
  n = Text.Length(d),
  y =
    if v = null then null
    else if Value.Is(v, type date) or Value.Is(v, type datetime) then Date.Year(v)
    else if v is number then v
    else if n = 2 then (let x = Number.FromText(d) in if x >= 80 then 1900 + x else 2000 + x)
    else if n = 4 then Number.FromText(d)
    else if Text.Contains(t, ".") and n = 5 then Number.FromText(Text.Start(d, 4))
    else if n >= 8 and Text.Length(t) = 10 and Text.Middle(t, 4, 1) = "-" then Number.FromText(Text.Start(d, 4))
    else if n >= 5 then Number.FromText(Text.End(d, 4))
    else null
in
  if y <> null and y >= 1980 and y <= 2020 then y else null),
  #"Removed columns" = Table.RemoveColumns(#"Added custom", {"Year"}),
  #"Reordered columns" = Table.ReorderColumns(#"Removed columns", {"Rank", "Name", "Year_Custom", "Platform", "Genre", "Publisher", "NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales", "Global_Sales"}),
  #"Changed column type 1" = Table.TransformColumnTypes(#"Reordered columns", {{"Year_Custom", Int64.Type}}),
  #"Replaced value 4" = Table.ReplaceValue(#"Changed column type 1", null, 0, Replacer.ReplaceValue, {"NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales"}),
  #"Replaced value 5" = Table.ReplaceValue(#"Replaced value 4", null, "Unknown", Replacer.ReplaceValue, {"Platform", "Genre", "Publisher"})
in
  #"Replaced value 5"