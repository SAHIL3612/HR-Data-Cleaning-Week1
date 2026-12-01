// ============================================================================
// Power Query (M) Script: HR Dataset Cleaning & Standardization
// Target File: HR_Raw_Dataset.xlsx (Sheet: HR_Raw_Data)
// Usage: In Power BI Desktop -> Transform Data -> New Source / Advanced Editor
// Note: Update FilePath below to match where HR_Raw_Dataset.xlsx is saved.
// ============================================================================
let
    // 1. Load Excel Workbook & Navigate to HR_Raw_Data Sheet
    FilePath = "C:\Users\Lenovo\.gemini\antigravity\scratch\HR_Data_Cleaning_Week1\HR_Raw_Dataset.xlsx",
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    HR_Raw_Data_Sheet = Source{[Item="HR_Raw_Data", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(HR_Raw_Data_Sheet, [PromoteAllScalars=true]),

    // 2. Remove Unnecessary Audit Column
    RemovedColumns = Table.RemoveColumns(PromotedHeaders, {"temp_audit_note"}),

    // 3. Clean Employee ID (Trim, Clean non-printables, Uppercase) & Deduplicate
    CleanedEmpId = Table.TransformColumns(
        RemovedColumns,
        {{"emp_id", each Text.Upper(Text.Trim(Text.Clean(Text.From(_)))), type text}}
    ),
    RemovedDuplicates = Table.Distinct(CleanedEmpId, {"emp_id"}),

    // 4. Standardize Text Columns (Department, Job Role, Gender, Attrition)
    StandardizedDept = Table.TransformColumns(
        RemovedDuplicates,
        {{"dept_name", each
            let
                s = Text.Lower(Text.Trim(Text.Clean(Text.From(_))))
            in
                if List.Contains({"hr", "h.r.", "human resource", "human resources"}, s) then "Human Resources"
                else if List.Contains({"it", "i.t.", "information tech", "info tech"}, s) then "IT"
                else if List.Contains({"fin", "finance"}, s) then "Finance"
                else if List.Contains({"sales", "sales dept"}, s) then "Sales"
                else if List.Contains({"mktg", "marketing"}, s) then "Marketing"
                else if List.Contains({"ops", "operations"}, s) then "Operations"
                else Text.Proper(s),
            type text
        }}
    ),

    StandardizedRole = Table.TransformColumns(
        StandardizedDept,
        {{"job_role", each
            let
                s = Text.Lower(Text.Trim(Text.Clean(Text.From(_))))
            in
                if s = "hr specialist" then "HR Specialist"
                else if s = "hr manager" then "HR Manager"
                else if s = "softwrae engineer" or s = "software engineer" then "Software Engineer"
                else if s = "sys admin" or s = "system administrator" then "System Administrator"
                else if s = "it support specialist" then "IT Support Specialist"
                else if s = "devops engineer" then "DevOps Engineer"
                else if s = "bdr" or s = "business development rep" then "Business Development Rep"
                else if s = "qa lead" or s = "quality assurance lead" then "Quality Assurance Lead"
                else Text.Proper(s),
            type text
        }}
    ),

    StandardizedGender = Table.TransformColumns(
        StandardizedRole,
        {{"gender", each
            if _ = null or Text.Trim(Text.From(_)) = "" then "Not Disclosed"
            else
                let s = Text.Lower(Text.Trim(Text.From(_))) in
                if List.Contains({"m", "male"}, s) then "Male"
                else if List.Contains({"f", "female"}, s) then "Female"
                else if List.Contains({"other", "non-binary", "nb"}, s) then "Other"
                else "Not Disclosed",
            type text
        }}
    ),

    StandardizedAttrition = Table.TransformColumns(
        StandardizedGender,
        {{"attrition_status", each
            let s = if _ = null then "" else Text.Lower(Text.Trim(Text.From(_))) in
            if List.Contains({"y", "yes", "1", "true"}, s) then "Yes" else "No",
            type text
        }}
    ),

    // 5. Parse Numeric Fields & Nullify Out-of-Range / Invalid Entries
    ParsedSalary = Table.TransformColumns(
        StandardizedAttrition,
        {{"annual_salary", each
            let
                raw = if _ = null then null else Text.Replace(Text.Replace(Text.Trim(Text.From(_)), "$", ""), ",", ""),
                num = try Number.From(raw) otherwise null
            in
                if num = null or num <= 0 or num > 500000 then null else num,
            type number
        }}
    ),

    ParsedAge = Table.TransformColumns(
        ParsedSalary,
        {{"age_yrs", each
            let num = try Int64.From(Text.Trim(Text.From(_))) otherwise null in
            if num = null or num < 18 or num > 70 then null else num,
            Int64.Type
        }}
    ),

    ParsedPerf = Table.TransformColumns(
        ParsedAge,
        {{"perf_rating", each
            let num = try Int64.From(Text.Trim(Text.From(_))) otherwise null in
            if num = null or num < 1 or num > 5 then null else num,
            Int64.Type
        }}
    ),

    ParsedAttendance = Table.TransformColumns(
        ParsedPerf,
        {{"attendance_pct", each
            let
                raw = if _ = null then null else Text.Replace(Text.Trim(Text.From(_)), "%", ""),
                num = try Number.From(raw) otherwise null
            in
                if num = null or num < 0 or num > 100 then null else Number.Round(num, 1),
            type number
        }}
    ),

    // Validate Experience against valid range (0..45) and Age - 18
    ValidatedExperience = Table.AddColumn(
        ParsedAttendance,
        "exp_clean",
        each
            let
                exp = try Int64.From(Text.Trim(Text.From([experience_yrs]))) otherwise null,
                age = [age_yrs]
            in
                if exp = null or exp < 0 or exp > 45 then null
                else if age <> null and exp > (age - 18) then null
                else exp,
        Int64.Type
    ),
    ReplacedExpCol = Table.RemoveColumns(ValidatedExperience, {"experience_yrs"}),
    RenamedExpCol = Table.RenameColumns(ReplacedExpCol, {{"exp_clean", "experience_yrs"}}),

    // 6. Parse Mixed Date Formats (yyyy-MM-dd, dd/MM/yyyy, MMM dd, yyyy)
    ParsedJoiningDate = Table.TransformColumns(
        RenamedExpCol,
        {{"joining_date", each
            if _ is date then _
            else if _ is datetime then Date.From(_)
            else
                let
                    s = Text.Trim(Text.From(_)),
                    d1 = try Date.FromText(s, [Format="yyyy-MM-dd", Culture="en-US"]) otherwise null,
                    d2 = if d1 <> null then d1 else try Date.FromText(s, [Format="dd/MM/yyyy", Culture="en-GB"]) otherwise null,
                    d3 = if d2 <> null then d2 else try Date.FromText(s, [Format="MMM dd, yyyy", Culture="en-US"]) otherwise null,
                    d4 = if d3 <> null then d3 else try Date.FromText(s, "en-US") otherwise null
                in
                    d4,
            type date
        }}
    ),

    // 7. Impute Missing Values (Median for Age/Experience/Perf/Dept Salary; Mean for Attendance)
    MedianAge = Int64.From(Number.Round(List.Median(List.RemoveNulls(ParsedJoiningDate[age_yrs])), 0)),
    ImputedAge = Table.ReplaceValue(ParsedJoiningDate, null, MedianAge, Replacer.ReplaceValue, {"age_yrs"}),

    MedianPerf = Int64.From(Number.Round(List.Median(List.RemoveNulls(ImputedAge[perf_rating])), 0)),
    ImputedPerf = Table.ReplaceValue(ImputedAge, null, MedianPerf, Replacer.ReplaceValue, {"perf_rating"}),

    MeanAtt = Number.Round(List.Average(List.RemoveNulls(ImputedPerf[attendance_pct])), 1),
    ImputedAtt = Table.ReplaceValue(ImputedPerf, null, MeanAtt, Replacer.ReplaceValue, {"attendance_pct"}),

    MedianExp = Int64.From(Number.Round(List.Median(List.RemoveNulls(ImputedAtt[experience_yrs])), 0)),
    ImputedExpStep = Table.AddColumn(
        ImputedAtt,
        "exp_final",
        each if [experience_yrs] <> null then [experience_yrs] else List.Min({MedianExp, List.Max({0, [age_yrs] - 18})}),
        Int64.Type
    ),
    CleanExpFinal = Table.RenameColumns(Table.RemoveColumns(ImputedExpStep, {"experience_yrs"}), {{"exp_final", "experience_yrs"}}),

    // Department-level Median Salary Imputation
    DeptMedians = Table.Group(
        CleanExpFinal,
        {"dept_name"},
        {{"DeptMedianSalary", each Number.Round(List.Median(List.RemoveNulls([annual_salary])), 0), type number}}
    ),
    MergedDeptMedian = Table.NestedJoin(CleanExpFinal, {"dept_name"}, DeptMedians, {"dept_name"}, "DeptLookup", JoinKind.LeftOuter),
    ExpandedDeptMedian = Table.ExpandTableColumn(MergedDeptMedian, "DeptLookup", {"DeptMedianSalary"}, {"DeptMedianSalary"}),
    ImputedSalaryStep = Table.AddColumn(
        ExpandedDeptMedian,
        "salary_final",
        each if [annual_salary] <> null then Number.Round([annual_salary], 0) else [DeptMedianSalary],
        Currency.Type
    ),
    CleanedSalaryFinal = Table.RemoveColumns(ImputedSalaryStep, {"annual_salary", "DeptMedianSalary"}),

    // 8. Rename Columns Professionally & Reorder
    RenamedColumns = Table.RenameColumns(
        CleanedSalaryFinal,
        {
            {"emp_id", "Employee ID"},
            {"age_yrs", "Age"},
            {"gender", "Gender"},
            {"dept_name", "Department"},
            {"job_role", "Job Role"},
            {"salary_final", "Salary (USD)"},
            {"joining_date", "Joining Date"},
            {"perf_rating", "Performance Rating"},
            {"experience_yrs", "Experience (Years)"},
            {"attendance_pct", "Attendance (%)"},
            {"attrition_status", "Attrition Status"}
        }
    ),

    ReorderedColumns = Table.ReorderColumns(
        RenamedColumns,
        {
            "Employee ID", "Age", "Gender", "Department", "Job Role",
            "Salary (USD)", "Joining Date", "Performance Rating",
            "Experience (Years)", "Attendance (%)", "Attrition Status"
        }
    ),

    // 9. Enforce Final Data Types & Sort by Employee ID
    TypedTable = Table.TransformColumnTypes(
        ReorderedColumns,
        {
            {"Employee ID", type text},
            {"Age", Int64.Type},
            {"Gender", type text},
            {"Department", type text},
            {"Job Role", type text},
            {"Salary (USD)", Currency.Type},
            {"Joining Date", type date},
            {"Performance Rating", Int64.Type},
            {"Experience (Years)", Int64.Type},
            {"Attendance (%)", type number},
            {"Attrition Status", type text}
        }
    ),
    SortedRows = Table.Sort(TypedTable, {{"Employee ID", Order.Ascending}})
in
    SortedRows
