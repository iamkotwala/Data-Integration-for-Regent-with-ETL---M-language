let
    Source = Excel.Workbook(Web.Contents("https://rtceducation-my.sharepoint.com/personal/vraj_kotwala_rcl_ac_uk/Documents/Debtor%20Files%20&%20Dashboard/0Combined_Copy_FeeIncomes/CombinedCopy_FeeIncomes_07_11_2025.xlsx"), null, true),
    #"Filtered Rows" = Table.SelectRows(Source, each [Name] = "_23_24" or [Name] = "_24_25" or [Name] = "_25_26" or [Name] = "_22_23"),
    #"Removed Columns" = Table.RemoveColumns(#"Filtered Rows",{"Item", "Kind", "Hidden"}),
    #"Expanded Data" = Table.ExpandTableColumn(#"Removed Columns", "Data", {"Name", "Transformed.Intake", "Transformed.UP", "Transformed.RCL ID", "Transformed.Uni Id", "Transformed.Lead Id", "Transformed.STUDENT NAME", "Transformed.STUDENT SURNAME", "Transformed.SSN / CAS", "Transformed.Course Ref", "Transformed.Course Name", "Transformed.Level", "Transformed.Fees", "Transformed.Scholarship", "Transformed.Term 1", "Transformed.Term 2", "Transformed.Term 3", "Transformed.BALANCE", "Transformed.Current Status", "Transformed.Enrolment", "Transformed.Campus", "Transformed.School", "Transformed.Bad Debt", "Transformed.Income Loss", "Transformed.LAD", "Transformed.Lead Source / ORP", "Transformed.ARWA", "Transformed.Payment Date", "Transformed.ORP%", "Transformed.ORP"}, {"Data.Name", "Data.Transformed.Intake", "Data.Transformed.UP", "Data.Transformed.RCL ID", "Data.Transformed.Uni Id", "Data.Transformed.Lead Id", "Data.Transformed.STUDENT NAME", "Data.Transformed.STUDENT SURNAME", "Data.Transformed.SSN / CAS", "Data.Transformed.Course Ref", "Data.Transformed.Course Name", "Data.Transformed.Level", "Data.Transformed.Fees", "Data.Transformed.Scholarship", "Data.Transformed.Term 1", "Data.Transformed.Term 2", "Data.Transformed.Term 3", "Data.Transformed.BALANCE", "Data.Transformed.Current Status", "Data.Transformed.Enrolment", "Data.Transformed.Campus", "Data.Transformed.School", "Data.Transformed.Bad Debt", "Data.Transformed.Income Loss", "Data.Transformed.LAD", "Data.Transformed.Lead Source / ORP", "Data.Transformed.ARWA", "Data.Transformed.Payment Date", "Data.Transformed.ORP%", "Data.Transformed.ORP"}),
    #"Removed Columns1" = Table.RemoveColumns(#"Expanded Data",{"Data.Transformed.Intake"}),
    #"Filtered Rows1" = Table.SelectRows(#"Removed Columns1", each ([Data.Transformed.UP] <> "CAS") and ([Data.Transformed.BALANCE] >= 1)),
    #"Filtered Rows2" = Table.SelectRows(#"Filtered Rows1", each true),
    CleanedNames = Table.TransformColumnNames(#"Filtered Rows2", each Text.Replace(_, "Data.Transformed.", "")),
    #"Renamed Columns" = Table.RenameColumns(CleanedNames,{{"Term 1", "Whats_Paid_Term1"}, {"Term 2", "Whats_Paid_Term2"}, {"Term 3", "Whats_Paid_Term3"}}),
    #"Added Custom" = Table.AddColumn(#"Renamed Columns", "NetFee(Fees-Scholarship)", each [Fees] + (if [Scholarship] = null then 0 else [Scholarship])),
    #"Added Custom1" = Table.AddColumn(#"Added Custom", "UG/PG/PGOnline", each if Text.Contains(Text.Lower([Course Name]), "online") then "PGOnline"
    else if Text.Contains(Text.Lower([Course Name]), "mba") or Text.Contains(Text.Lower([Course Name]), "msc") then "PG"
    else "UG"),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Custom1",{{"UG/PG/PGOnline", type text}}),
    #"Filtered Rows3" = Table.SelectRows(#"Changed Type", each ([RCL ID] <> null)),
    #"Split Column by Character Transition" = Table.SplitColumn(#"Filtered Rows3", "Level", Splitter.SplitTextByCharacterTransition((c) => not List.Contains({"0".."9"}, c), {"0".."9"}), {"Level.1", "Level"}),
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
    #"Added Custom3" = Table.AddColumn(#"Added Custom2", "Term1_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.3333 else [#"NetFee(Fees-Scholarship)"] * 0.25),
    #"Added Custom4" = Table.AddColumn(#"Added Custom3", "Term2_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.3333 else [#"NetFee(Fees-Scholarship)"] * 0.25),
    #"Added Custom5" = Table.AddColumn(#"Added Custom4", "Term3_Split", each if Text.Contains([#"UG/PG/PGOnline"], "PG") then [#"NetFee(Fees-Scholarship)"] * 0.3334 else [#"NetFee(Fees-Scholarship)"] * 0.50),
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
#"Expanded TermDateTable" = Table.ExpandTableColumn(#"Merged Queries", "TermDateTable", {"TermDate1", "TermDate2", "TermDate3", "PGOnline-TD1", "PGOnline-TD2", "PGOnline-TD3"}, {"TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3", "TermDateTable.PGOnline-TD1", "TermDateTable.PGOnline-TD2", "TermDateTable.PGOnline-TD3"}),
#"Merged Queries1" = Table.NestedJoin(#"Expanded TermDateTable", {"Data.Name"}, DueDateTable, {"Intake_"}, "DueDateTable", JoinKind.LeftOuter),
#"Expanded DueDateTable" = Table.ExpandTableColumn(#"Merged Queries1", "DueDateTable", {"DueDate1", "DueDate2", "DueDate3"}, {"DueDateTable.DueDate1", "DueDateTable.DueDate2", "DueDateTable.DueDate3"}),
#"Merged Queries2" = Table.NestedJoin(#"Expanded DueDateTable", {"RCL ID"}, PG_DAS, {"Ref ID"}, "PG_DAS", JoinKind.LeftOuter),
#"Expanded PG_DAS" = Table.ExpandTableColumn(#"Merged Queries2", "PG_DAS", {"Payment Due Date (1)", "Payment Due Date (2)", "Payment Due Date (3)"}, {"PG_DAS.Payment Due Date (1)", "PG_DAS.Payment Due Date (2)", "PG_DAS.Payment Due Date (3)"}),
#"Added Custom9" = Table.AddColumn(#"Expanded PG_DAS", "MasterTermDate1", each if [#"UG/PG/PGOnline"] = "PGOnline" then [#"TermDateTable.PGOnline-TD1"] else [TermDateTable.TermDate1]),
#"Added Custom10" = Table.AddColumn(#"Added Custom9", "MasterTermDate2", each if [#"UG/PG/PGOnline"] = "PGOnline" then [#"TermDateTable.PGOnline-TD2"] else [TermDateTable.TermDate2]),
#"Added Custom11" = Table.AddColumn(#"Added Custom10", "MasterTermDate3", each if [#"UG/PG/PGOnline"] = "PGOnline" then [#"TermDateTable.PGOnline-TD3"] else [TermDateTable.TermDate3]),
#"Changed Type1" = Table.TransformColumnTypes(#"Added Custom11",{{"MasterTermDate1", type date}, {"MasterTermDate2", type date}, {"MasterTermDate3", type date}}),
#"Added Custom12" = Table.AddColumn(#"Changed Type1", "MasterDueDate1", each if [#"PG_DAS.Payment Due Date (1)"] = null then [DueDateTable.DueDate1] else [#"PG_DAS.Payment Due Date (1)"]),
#"Added Custom13" = Table.AddColumn(#"Added Custom12", "MasterDueDate2", each if [#"PG_DAS.Payment Due Date (2)"] is null then [DueDateTable.DueDate2] else [#"PG_DAS.Payment Due Date (2)"]),
#"Added Custom14" = Table.AddColumn(#"Added Custom13", "MasterDueDate3", each if [#"PG_DAS.Payment Due Date (3)"] = null then [DueDateTable.DueDate3] else [#"PG_DAS.Payment Due Date (3)"]),
#"Changed Type2" = Table.TransformColumnTypes(#"Added Custom14",{{"MasterDueDate1", type date}, {"MasterDueDate2", type date}, {"MasterDueDate3", type date}}),
#"Added Custom15" = Table.AddColumn(#"Changed Type2", "Intake_CourRef", each let a = Text.Start([Data.Name], 4),
    digits = Text.Select([Course Ref], {"0".."9"}),
    b = Text.Start(digits, 2),
    result = a & b
    in result),
    #"Reordered Columns" = Table.ReorderColumns(#"Added Custom15",{"Name", "Data.Name", "Intake_CourRef", "UP", "RCL ID", "Uni Id", "Lead Id", "STUDENT NAME", "STUDENT SURNAME", "SSN / CAS", "Course Ref", "Course Name", "Level", "Fees", "Scholarship", "Whats_Paid_Term1", "Whats_Paid_Term2", "Whats_Paid_Term3", "BALANCE", "Current Status", "Enrolment", "Campus", "School", "Bad Debt", "Income Loss", "LAD", "Payment Date", "ORP%", "ORP", "NetFee(Fees-Scholarship)", "UG/PG/PGOnline", "Year", "Term1_Split", "Term2_Split", "Term3_Split", "Term1Due", "Term2Due", "Term3Due", "TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3", "TermDateTable.PGOnline-TD1", "TermDateTable.PGOnline-TD2", "TermDateTable.PGOnline-TD3", "DueDateTable.DueDate1", "DueDateTable.DueDate2", "DueDateTable.DueDate3", "PG_DAS.Payment Due Date (1)", "PG_DAS.Payment Due Date (2)", "PG_DAS.Payment Due Date (3)", "MasterTermDate1", "MasterTermDate2", "MasterTermDate3", "MasterDueDate1", "MasterDueDate2", "MasterDueDate3"}),
    #"Added Custom16" = Table.AddColumn(#"Reordered Columns", "FormattedMasterDueDate1", each if [Term1Due] = 0 then null else [MasterDueDate1]),
    #"Added Custom17" = Table.AddColumn(#"Added Custom16", "FormattedMasterDueDate2", each if [Term2Due] = 0 then null else [MasterDueDate2]),
    #"Added Custom18" = Table.AddColumn(#"Added Custom17", "FormattedMasterDueDate3", each if [Term3Due] = 0 then null else [MasterDueDate3]),


    //filter future due dates and remove all blanks
    // Step 1: Remove future dates in Date3
RemoveFutureDate3 = Table.TransformColumns(#"Added Custom18", {
    {"FormattedMasterDueDate3", each if _ <> null and _ > Date.EndOfMonth(DateTime.Date(DateTime.LocalNow())) then null else _, type nullable date}
}),

// Step 2: Remove future dates in Date2
RemoveFutureDate2 = Table.TransformColumns(RemoveFutureDate3, {
    {"FormattedMasterDueDate2", each if _ <> null and _ > Date.EndOfMonth(DateTime.Date(DateTime.LocalNow())) then null else _, type nullable date}
}),

 // Step 3: Remove future dates in Date1
RemoveFutureDate1 = Table.TransformColumns(RemoveFutureDate2, {
    {"FormattedMasterDueDate1", each if _ <> null and _ > Date.EndOfMonth(DateTime.Date(DateTime.LocalNow())) then null else _, type nullable date}
}),

    #"Changed Type3" = Table.TransformColumnTypes(RemoveFutureDate1,{{"LAD", type date}, {"Income Loss", type number}, {"Bad Debt", type number}, {"Payment Date", type date}, {"ORP%", Percentage.Type}, {"NetFee(Fees-Scholarship)", type number}, {"Term1_Split", type number}, {"Term2_Split", type number}, {"Term3_Split", type number}}),
    #"Added Custom21" = Table.AddColumn(#"Changed Type3", "Master_Term1Due", each if [FormattedMasterDueDate1] = null 
  then 0 
  else [Term1Due]),
    #"Added Custom22" = Table.AddColumn(#"Added Custom21", "Master_Term2Due", each if [FormattedMasterDueDate2] = null 
  then 0 
  else [Term2Due]),
    #"Added Custom23" = Table.AddColumn(#"Added Custom22", "Master_Term3Due", each if [FormattedMasterDueDate3] = null 
  then 0 
  else [Term3Due]),

#"Removed All Zero Rows" = Table.SelectRows(
   #"Added Custom23",
    each
        let
            v1 = try Number.From([Master_Term1Due]) otherwise null,
            v2 = try Number.From([Master_Term2Due]) otherwise null,
            v3 = try Number.From([Master_Term3Due]) otherwise null,
            allZero = (v1 <> null and v1 = 0) and (v2 <> null and v2 = 0) and (v3 <> null and v3 = 0)
        in
            not allZero
),


    #"Added Custom19" = Table.AddColumn(#"Removed All Zero Rows", "check", each let
            lad = [LAD],
            term1 = [MasterTermDate1],
            term2 = [MasterTermDate2],
            term3 = [MasterTermDate3],
            bal = [BALANCE],
            
            // Logic with new column names
            result =
        if lad = null then
            null
        else if lad >= term3 then
            [status = "Liable for Term 3", DueTerm1_Withdrawn = [Term1Due], DueTerm2_Withdrawn = [Term2Due], DueTerm3_Withdrawn = [Term3Due]]
        else if lad >= term2 then
            [status = "Liable for Term 2", DueTerm1_Withdrawn = bal/2, DueTerm2_Withdrawn = bal/2, DueTerm3_Withdrawn = 0]
        else if lad >= term1 then
            [status = "Liable for Term 1", DueTerm1_Withdrawn = bal, DueTerm2_Withdrawn = 0, DueTerm3_Withdrawn = 0]
        else
            [status = "Before all terms", DueTerm1_Withdrawn = 0, DueTerm2_Withdrawn = 0, DueTerm3_Withdrawn = 0]
in
    result),
    #"Expanded check" = Table.ExpandRecordColumn(#"Added Custom19", "check", {"status", "DueTerm1_Withdrawn", "DueTerm2_Withdrawn", "DueTerm3_Withdrawn"}, {"check.status", "check.DueTerm1_Withdrawn", "check.DueTerm2_Withdrawn", "check.DueTerm3_Withdrawn"}),
    #"Sorted Rows" = Table.Sort(#"Expanded check",{{"LAD", Order.Descending}}),
    #"Added Custom20" = Table.AddColumn(#"Sorted Rows", "HEPrimSecKey", each [RCL ID]&"_"&[Intake_CourRef]&"_"&[Year]),
    #"Reordered Columns1" = Table.ReorderColumns(#"Added Custom20",{"HEPrimSecKey", "Name", "Data.Name", "Intake_CourRef", "UP", "RCL ID", "Uni Id", "Lead Id", "STUDENT NAME", "STUDENT SURNAME", "SSN / CAS", "Course Ref", "Course Name", "Level", "Fees", "Scholarship", "Whats_Paid_Term1", "Whats_Paid_Term2", "Whats_Paid_Term3", "BALANCE", "Current Status", "Enrolment", "Campus", "School", "Bad Debt", "Income Loss", "Lead Source / ORP", "ARWA", "LAD", "Payment Date", "ORP%", "ORP", "NetFee(Fees-Scholarship)", "UG/PG/PGOnline", "Year", "Term1_Split", "Term2_Split", "Term3_Split", "Term1Due", "Term2Due", "Term3Due", "TermDateTable.TermDate1", "TermDateTable.TermDate2", "TermDateTable.TermDate3", "TermDateTable.PGOnline-TD1", "TermDateTable.PGOnline-TD2", "TermDateTable.PGOnline-TD3", "DueDateTable.DueDate1", "DueDateTable.DueDate2", "DueDateTable.DueDate3", "PG_DAS.Payment Due Date (1)", "PG_DAS.Payment Due Date (2)", "PG_DAS.Payment Due Date (3)", "MasterTermDate1", "MasterTermDate2", "MasterTermDate3", "MasterDueDate1", "MasterDueDate2", "MasterDueDate3", "FormattedMasterDueDate1", "FormattedMasterDueDate2", "FormattedMasterDueDate3", "Master_Term1Due", "Master_Term2Due", "Master_Term3Due", "check.status", "check.DueTerm1_Withdrawn", "check.DueTerm2_Withdrawn", "check.DueTerm3_Withdrawn"})
in
    #"Reordered Columns1"