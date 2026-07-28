let
    Quelle = Excel.CurrentWorkbook(){[Name="Tabelle1"]}[Content],
    #"Geänderter Typ" = Table.TransformColumnTypes(Quelle,{{"Col1", Int64.Type}, {"Col2", Int64.Type}, {"ColFormel", Int64.Type}})
in
    #"Geänderter Typ"
