let
    Source = Excel.Workbook(Web.Contents("https://rtceducation-my.sharepoint.com/personal/vraj_kotwala_rcl_ac_uk/Documents/Debtor%20Files%20&%20Dashboard/0Combined_Copy_FeeIncomes/CombinedCopy_FeeIncomes_02_10_2025.xlsx"), null, true),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "_23_24" or [Name] = "_24_25" or [Name] = "_25_26")),
    #"Removed Columns" = Table.RemoveColumns(#"Filtered Rows",{"Item", "Kind", "Hidden"}),
    #"Expanded Data" = Table.ExpandTableColumn(#"Removed Columns", "Data", {"Name", "Transformed.Intake", "Transformed.UP", "Transformed.RCL ID", "Transformed.Uni Id", "Transformed.Lead Id", "Transformed.STUDENT NAME", "Transformed.STUDENT SURNAME", "Transformed.SSN / CAS", "Transformed.Course Ref", "Transformed.Course Name", "Transformed.Level", "Transformed.Fees", "Transformed.Scholarship", "Transformed.Term 1", "Transformed.Term 2", "Transformed.Term 3", "Transformed.BALANCE", "Transformed.Current Status", "Transformed.Enrolment", "Transformed.Campus", "Transformed.School", "Transformed.Bad Debt", "Transformed.Income Loss", "Transformed.LAD", "Transformed.Lead Source / ORP", "Transformed.ARWA", "Transformed.Payment Date", "Transformed.ORP%", "Transformed.ORP"}, {"Data.Name", "Data.Transformed.Intake", "Data.Transformed.UP", "Data.Transformed.RCL ID", "Data.Transformed.Uni Id", "Data.Transformed.Lead Id", "Data.Transformed.STUDENT NAME", "Data.Transformed.STUDENT SURNAME", "Data.Transformed.SSN / CAS", "Data.Transformed.Course Ref", "Data.Transformed.Course Name", "Data.Transformed.Level", "Data.Transformed.Fees", "Data.Transformed.Scholarship", "Data.Transformed.Term 1", "Data.Transformed.Term 2", "Data.Transformed.Term 3", "Data.Transformed.BALANCE", "Data.Transformed.Current Status", "Data.Transformed.Enrolment", "Data.Transformed.Campus", "Data.Transformed.School", "Data.Transformed.Bad Debt", "Data.Transformed.Income Loss", "Data.Transformed.LAD", "Data.Transformed.Lead Source / ORP", "Data.Transformed.ARWA", "Data.Transformed.Payment Date", "Data.Transformed.ORP%", "Data.Transformed.ORP"}),
    #"Removed Columns1" = Table.RemoveColumns(#"Expanded Data",{"Data.Transformed.Intake"}),
    #"Filtered Rows1" = Table.SelectRows(#"Removed Columns1", each ([Data.Transformed.UP] = "CAS")),
    #"Filtered Rows2" = Table.SelectRows(#"Filtered Rows1", each true),
    CleanedNames = Table.TransformColumnNames(#"Filtered Rows2", each Text.Replace(_, "Data.Transformed.", "")),
    #"Renamed Columns" = Table.RenameColumns(CleanedNames,{{"Term 1", "Whats_Paid_Term1"}, {"Term 2", "Whats_Paid_Term2"}, {"Term 3", "Whats_Paid_Term3"}}),
    #"Added Custom" = Table.AddColumn(#"Renamed Columns", "NetFee(Fees-Scholarship)", each [Fees] + (if [Scholarship] = null then 0 else [Scholarship])),
    #"Added Custom1" = Table.AddColumn(#"Added Custom", "UG/PG/PGOnline", each if Text.Contains(Text.Lower([Course Name]), "online") then "PGOnline"
    else if Text.Contains(Text.Lower([Course Name]), "mba") or Text.Contains(Text.Lower([Course Name]), "msc") then "PG"
    else "UG"),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Custom1",{{"UG/PG/PGOnline", type text}}),
    #"Split Column by Character Transition" = Table.SplitColumn(#"Changed Type", "Level", Splitter.SplitTextByCharacterTransition((c) => not List.Contains({"0".."9"}, c), {"0".."9"}), {"Level.1", "Level"}),
    #"Removed Columns2" = Table.RemoveColumns(#"Split Column by Character Transition",{"Level.1"}),
    #"Added Custom2" = Table.AddColumn(#"Removed Columns2", "Year", each let
        lvl = [Level],
        course = Text.Lower([Course Name])
    in
        if lvl = "7" then "1"
        else if Text.Contains(course, "top") then "1"
        else if lvl = "6" then
            if Text.Contains(course, "foundation") then "4" else "3"
        else if lvl = "5" then
            if Text.Contains(course, "foundation") then "3" else "2"
        else if lvl = "4" then
            if Text.Contains(course, "foundation") then "2" else "1"
        else if lvl = "3" then "1"
        else 
            null),
    #"Added Custom3" = Table.AddColumn(#"Added Custom2", "Term1_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.5 else [#"NetFee(Fees-Scholarship)"] * 0.5),
    #"Added Custom4" = Table.AddColumn(#"Added Custom3", "Term2_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.25 else [#"NetFee(Fees-Scholarship)"] * 0.25),
    #"Added Custom5" = Table.AddColumn(#"Added Custom4", "Term3_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.25 else [#"NetFee(Fees-Scholarship)"] * 0.25),
     
     
     //---------------------------------------------------------
// STEP 1: Calculate Term1Due
//---------------------------------------------------------
#"Added Custom6" = Table.AddColumn(#"Added Custom5", "Term1Due", each
    let
        // Convert paid values to positive numbers.
        // dataset has negative payments (credits), so we take the absolute.
        p1 = if [Whats_Paid_Term1] = null then 0 else Number.Abs([Whats_Paid_Term1]),
        p2 = if [Whats_Paid_Term2] = null then 0 else Number.Abs([Whats_Paid_Term2]),
        p3 = if [Whats_Paid_Term3] = null then 0 else Number.Abs([Whats_Paid_Term3]),

        // Total amount paid so far (t0)
        t0 = p1 + p2 + p3,

        // Split for Term 1
        s1 = if [Term1_Split] = null then 0 else [Term1_Split],

        // Calculate remaining dues for Term 1
        d1 = s1 - t0
    in
        // Clamp negative results to 0 (no negative dues)
        if d1 < 0 then 0 else d1,
    type number),


//---------------------------------------------------------
// STEP 2: Calculate Term2Due
//---------------------------------------------------------
#"Added Custom7" = Table.AddColumn(#"Added Custom6", "Term2Due", each
    let
        // Again, ensure payments are treated as positive
        p1 = if [Whats_Paid_Term1] = null then 0 else Number.Abs([Whats_Paid_Term1]),
        p2 = if [Whats_Paid_Term2] = null then 0 else Number.Abs([Whats_Paid_Term2]),
        p3 = if [Whats_Paid_Term3] = null then 0 else Number.Abs([Whats_Paid_Term3]),
        t0 = p1 + p2 + p3,

        // Term 1 and Term 2 split values
        s1 = if [Term1_Split] = null then 0 else [Term1_Split],
        s2 = if [Term2_Split] = null then 0 else [Term2_Split],

        // Remaining after paying Term 1
        rem1 = t0 - s1,
        rem1p = if rem1 < 0 then 0 else rem1,

        // Term 2 due is its split minus remaining after Term 1
        d2 = s2 - rem1p
    in
        if d2 < 0 then 0 else d2,
    type number),


//---------------------------------------------------------
// STEP 3: Calculate Term3Due
//---------------------------------------------------------
#"Added Custom8" = Table.AddColumn(#"Added Custom7", "Term3Due", each
    let
        // Convert negatives to positive payment values
        p1 = if [Whats_Paid_Term1] = null then 0 else Number.Abs([Whats_Paid_Term1]),
        p2 = if [Whats_Paid_Term2] = null then 0 else Number.Abs([Whats_Paid_Term2]),
        p3 = if [Whats_Paid_Term3] = null then 0 else Number.Abs([Whats_Paid_Term3]),
        t0 = p1 + p2 + p3,

        // Split values for all three terms
        s1 = if [Term1_Split] = null then 0 else [Term1_Split],
        s2 = if [Term2_Split] = null then 0 else [Term2_Split],
        s3 = if [Term3_Split] = null then 0 else [Term3_Split],

        // Remaining after paying Term 1
        rem1  = t0 - s1,
        rem1p = if rem1 < 0 then 0 else rem1,

        // Remaining after paying Term 2 as well
        rem2  = rem1p - s2,
        rem2p = if rem2 < 0 then 0 else rem2,

        // Term 3 due is its split minus remaining after previous terms
        d3    = s3 - rem2p
    in
        if d3 < 0 then 0 else d3,
    type number),

        
    #"Merged Queries" = Table.NestedJoin(#"Added Custom8", {"Data.Name"}, TermDateTable, {"Intake_"}, "TermDateTable", JoinKind.LeftOuter),
    #"Expanded TermDateTable" = Table.ExpandTableColumn(#"Merged Queries", "TermDateTable", {"TermDate1", "TermDate2", "TermDate3"}, {"TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3"}),
    #"Merged Queries1" = Table.NestedJoin(#"Expanded TermDateTable", {"Lead Id"}, FirstYear, {"Ref ID"}, "FirstYear", JoinKind.LeftOuter),
    #"Expanded FirstYear" = Table.ExpandTableColumn(#"Merged Queries1", "FirstYear", {"Term 1 Due Date", "Term 2 Due Date", "Term 3 Due Date"}, {"FirstYear.Term 1 Due Date", "FirstYear.Term 2 Due Date", "FirstYear.Term 3 Due Date"}),

     #"Added Custom15" = Table.AddColumn(#"Expanded FirstYear", "Intake_CourRef", each let a = Text.Start([Data.Name], 4),
    digits = Text.Select([Course Ref], {"0".."9"}),
    b = Text.Start(digits, 2),
    result = a & b
    in result),
    #"Added Custom12" = Table.AddColumn(#"Added Custom15", "PrimSecKey", each [Lead Id] & "_" & [Intake_CourRef] & "_" & [Year]),
    #"Removed Duplicates" = Table.Distinct(#"Added Custom12", {"PrimSecKey"}),
    #"Added Custom13" = Table.AddColumn(#"Removed Duplicates", "HEPrimSecKey", each [RCL ID] & "_" & [Intake_CourRef] & "_" & [Year]),
    



    #"Merged Queries3" = Table.NestedJoin(#"Added Custom13", {"HEPrimSecKey"}, Instalments2, {"PrimSecKey"}, "Instalments2", JoinKind.LeftOuter),
    #"Expanded Instalments1" = Table.ExpandTableColumn(#"Merged Queries3", "Instalments2", {"Payment Due Date (1)", "Payment Due Date (2)", "Payment Due Date (3)"}, {"Instalments2.Payment Due Date (1)", "Instalments2.Payment Due Date (2)", "Instalments2.Payment Due Date (3)"}),





    #"Added Custom9" = Table.AddColumn(#"Expanded Instalments1", "MasterDueDate1", each if [Enrolment] = "New" then
        if [FirstYear.Term 1 Due Date] <> null then
            [FirstYear.Term 1 Due Date]
        else
            [TermDateTable.TermDate1]
    else if [Enrolment] = "Progressing" then
        if [#"Instalments2.Payment Due Date (1)"] = null then
            [TermDateTable.TermDate1]
        else
            [#"Instalments2.Payment Due Date (1)"]
    else
        null),
    #"Changed Type1" = Table.TransformColumnTypes(#"Added Custom9",{{"MasterDueDate1", type date}}),


    #"Added Custom10" = Table.AddColumn(#"Changed Type1", "MasterDueDate2", each if [Enrolment] = "New" then 
        if [FirstYear.Term 2 Due Date] <> null then
            [FirstYear.Term 2 Due Date]
        else
            [TermDateTable.TermDate1]
    else if [Enrolment] = "Progressing" then
        if [#"Instalments2.Payment Due Date (2)"] = null then
            null
        else
            [#"Instalments2.Payment Due Date (2)"]
    else
        null),


    #"Added Custom11" = Table.AddColumn(#"Added Custom10", "MasterDueDate3", each if [Enrolment] = "New" then
    if [FirstYear.Term 3 Due Date] <> null then
            [FirstYear.Term 3 Due Date]
        else
            [TermDateTable.TermDate1]
    else if [Enrolment] = "Progressing" then
        if [#"Instalments2.Payment Due Date (3)"] = null then
            null
        else
            [#"Instalments2.Payment Due Date (3)"]
    else
        null),

    #"Changed Type2" = Table.TransformColumnTypes(#"Added Custom11",{{"MasterDueDate2", type date}, {"MasterDueDate3", type date}}),
    #"Reordered Columns" = Table.ReorderColumns(#"Changed Type2",{"PrimSecKey", "HEPrimSecKey", "Name", "Data.Name", "Intake_CourRef", "UP", "RCL ID", "Uni Id", "Lead Id", "STUDENT NAME", "STUDENT SURNAME", "SSN / CAS", "Course Ref", "Course Name", "Level", "Fees", "Scholarship", "Whats_Paid_Term1", "Whats_Paid_Term2", "Whats_Paid_Term3", "BALANCE", "Current Status", "Enrolment", "Campus", "School", "Bad Debt", "Income Loss", "LAD", "Payment Date", "ORP%", "ORP", "NetFee(Fees-Scholarship)", "UG/PG/PGOnline", "Year", "Term1_Split", "Term2_Split", "Term3_Split", "Term1Due", "Term2Due", "Term3Due", "TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3", "FirstYear.Term 1 Due Date", "FirstYear.Term 2 Due Date", "FirstYear.Term 3 Due Date", "Instalments2.Payment Due Date (1)", "Instalments2.Payment Due Date (2)", "Instalments2.Payment Due Date (3)", "MasterDueDate1", "MasterDueDate2", "MasterDueDate3"}),
    ReplacedNulls = Table.ReplaceValue(#"Reordered Columns", null, each [MasterDueDate1], Replacer.ReplaceValue, {"MasterDueDate2"}),
    ReplacedNulls1 = Table.ReplaceValue(ReplacedNulls, null, each [MasterDueDate1], Replacer.ReplaceValue, {"MasterDueDate3"}),
    #"Changed Type3" = Table.TransformColumnTypes(ReplacedNulls1,{{"MasterDueDate3", type date}, {"MasterDueDate2", type date}}),
    #"Added Custom14" = Table.AddColumn(
    #"Changed Type3", 
    "MasterDueDate3_dtrmd", 
    each if [Term3Due] = 0 
        then null 
        else if [MasterDueDate3] > Date.EndOfMonth(Date.From(DateTime.LocalNow())) 
            then null 
            else [MasterDueDate3]
),
    #"Added Custom16" = Table.AddColumn(
    #"Added Custom14", 
    "MasterDueDate2_dtrmd", 
    each if [Term2Due] = 0 
        then null 
        else if [MasterDueDate2] > Date.EndOfMonth(Date.From(DateTime.LocalNow())) 
            then null 
            else [MasterDueDate2]
),
    #"Added Custom17" = Table.AddColumn(
    #"Added Custom16", 
    "MasterDueDate1_dtrmd", 
    each if [Term1Due] = 0 
        then null 
        else if [MasterDueDate1] > Date.EndOfMonth(Date.From(DateTime.LocalNow())) 
            then null 
            else [MasterDueDate1]
),
    #"Reordered Columns1" = Table.ReorderColumns(#"Added Custom17",{"PrimSecKey", "HEPrimSecKey", "Name", "Data.Name", "Intake_CourRef", "UP", "RCL ID", "Uni Id", "Lead Id", "STUDENT NAME", "STUDENT SURNAME", "SSN / CAS", "Course Ref", "Course Name", "Level", "Fees", "Scholarship", "Whats_Paid_Term1", "Whats_Paid_Term2", "Whats_Paid_Term3", "BALANCE", "Current Status", "Enrolment", "Campus", "School", "Lead Source / ORP", "ARWA", "Bad Debt", "Income Loss", "LAD", "Payment Date", "ORP%", "ORP", "NetFee(Fees-Scholarship)", "UG/PG/PGOnline", "Year", "Term1_Split", "Term2_Split", "Term3_Split", "Term1Due", "Term2Due", "Term3Due", "TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3", "FirstYear.Term 1 Due Date", "FirstYear.Term 2 Due Date", "FirstYear.Term 3 Due Date", "Instalments2.Payment Due Date (1)", "Instalments2.Payment Due Date (2)", "Instalments2.Payment Due Date (3)", "MasterDueDate1", "MasterDueDate2", "MasterDueDate3", "MasterDueDate1_dtrmd", "MasterDueDate2_dtrmd", "MasterDueDate3_dtrmd"}),
    #"Added Custom18" = Table.AddColumn(#"Reordered Columns1", "Master_Term1Due", each if [MasterDueDate1_dtrmd] = null 
  then 0 
  else [Term1Due]),
    #"Added Custom19" = Table.AddColumn(#"Added Custom18", "Master_Term2Due", each if [MasterDueDate2_dtrmd] = null 
  then 0 
  else [Term2Due]),
    #"Added Custom20" = Table.AddColumn(#"Added Custom19", "Master_Term3Due", each if [MasterDueDate3_dtrmd] = null 
  then 0 
  else [Term3Due])
in
    #"Added Custom20"