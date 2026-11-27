let
    Source = Excel.CurrentWorkbook(){[Name="Table1"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Ad Date", type date}, {"Channel Name", type text}, {"Company", type text}, {"Ad Type", type text}, {"Peak/Off-Peak", type text}, {"Customize Peak/off-Peak", type text}, {"Telecast Time", type number}, {"Ad Dur(Sec)", Int64.Type}, {"Ad Name", type text}, {"Ad Name(Internal)", type text}, {"Brand", type text}, {"Sub Brand", type text}, {"Product Type", type text}, {"Product", type text}, {"Program Type", type text}, {"Program Name", type text}, {"Break & Placing", type text}, {"Break Type", type text}, {"Ad Qty", Int64.Type}, {"Ad Pos", Int64.Type}, {"Campaign", type text}, {"Price(BDT)", Int64.Type}, {"Incomplete Ad", type any}, {"MindShare Ad Date", type date}, {"MindShare Slot", type time}, {"Operator", type text}}),
    #"Added Custom (Updated Ad Name)" = Table.AddColumn(#"Changed Type", "Updated Ad Name", each let
        adType = [Ad Type],
        adName = [Ad Name],
        lowerAdName = Text.Lower(adName)
    in
        if adType = "L-Shape" and 
           not Text.Contains(lowerAdName, "l-shape") and
           not Text.Contains(lowerAdName, "l shape") and
           not Text.Contains(lowerAdName, "o-shape") then
            adName & " L-Shape"

        else if adType = "Pop Up" and 
                not Text.Contains(lowerAdName, "pop up") and
                not Text.Contains(lowerAdName, "l-shape") then
            adName & " Pop Up"

        else
            adName),
    #"Removed ""Ad Name"" column" = Table.RemoveColumns(#"Added Custom (Updated Ad Name)",{"Ad Name"}),
    #"Reordered Columns (Updated Ad Name)" = Table.ReorderColumns(#"Removed ""Ad Name"" column",{"Ad Date", "Channel Name", "Company", "Ad Type", "Peak/Off-Peak", "Customize Peak/off-Peak", "Telecast Time", "Ad Dur(Sec)", "Updated Ad Name", "Ad Name(Internal)", "Brand", "Sub Brand", "Product Type", "Product", "Program Type", "Program Name", "Break & Placing", "Break Type", "Ad Qty", "Ad Pos", "Campaign", "Price(BDT)", "Incomplete Ad", "MindShare Ad Date", "MindShare Slot", "Operator"}),
    #"Renamed Columns (Ad Name)" = Table.RenameColumns(#"Reordered Columns (Updated Ad Name)",{{"Updated Ad Name", "Ad Name"}}),
    #"Added Custom (Lornex)" = Table.AddColumn(#"Renamed Columns (Ad Name)", "Lornex Keep", each let
        adType = [Ad Type],
        product = [Product],
        company = [Company],
        channel = [Channel Name],
        incompleteAd = [Incomplete Ad],
        adDur = [#"Ad Dur(Sec)"],

        allowedTVCProducts = {"Microwave Oven", "Washing Machine", "Refrigerator", "Air Conditioner", "Television", "Kitchen Appliance", "Electronics Mixed"},
        allowedLSPUCompanies = {"Lornex Technologies Ltd", "Xantora Group"},
        excludedChannels = {"Velnora TV", "Flixora", "Zorwick News"},
        excludedProductsLSPU = {
            "Blender", "Bulb/Tube Light/Lamp", "Cable", "Fan", "Gas Stove", 
            "Rice Cooker", "Switch", "Grinder", "Geyser", "Kettle", 
            "Electrical Accessories", "Home Appliance", "Cookwares"
        }
    in
        if not List.Contains({"TVC", "L-Shape", "Pop Up"}, adType) or
           (adType = "TVC" and not List.Contains(allowedTVCProducts, product)) or
           (List.Contains({"L-Shape", "Pop Up"}, adType) and not List.Contains(allowedLSPUCompanies, company)) or
           List.Contains(excludedChannels, channel) or
           incompleteAd = "Channel Problem" or
           (adType = "TVC" and adDur > 150) or
           (List.Contains({"L-Shape", "Pop Up"}, adType) and List.Contains(excludedProductsLSPU, product))
        then "Delete"
        else "Keep"),
    #"Filtered Rows (Keep)" = Table.SelectRows(#"Added Custom (Lornex)", each ([Lornex Keep] = "Keep")),
    #"Removed Columns (Lornex Keep)" = Table.RemoveColumns(#"Filtered Rows (Keep)",{"Lornex Keep"})
in
    #"Removed Columns (Lornex Keep)"