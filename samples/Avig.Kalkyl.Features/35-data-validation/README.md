# Data validation

`AddDataValidation` is Data, Data Validation: a drop-down list (written out or from cells), whole numbers,
decimals, dates and lengths within limits, or a formula of your own. A rule can show an input message when
the cell is selected, and an error message that stops the input, warns or only informs.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Hours"));
Worksheet lists = SampleData.Check(book.AddSheet("Lists"));
string[] headings = ["Task", "Status", "Person", "Hours", "Date"];

for (int column = 0; column < headings.Length; column++)
{
    sheet[0, column] = Cell.Of(headings[column]).Bold().Background("#DDEBF7");
}

lists["A1"] = "Ada";
lists["A2"] = "Bo";
sheet["A2"] = "Order chairs";
sheet["B2"] = "Open";
sheet["C2"] = "Ada";
sheet["D2"] = 6;
sheet["E2"] = Cell.Of(new DateOnly(2026, 3, 2)).NumberFormat("yyyy-mm-dd");
sheet.SetColumnWidth(0, 16);
sheet.SetColumnWidth(4, 12);

sheet.AddDataValidation("B2:B100", DataValidation.List("Open", "Done", "Cancelled"));
sheet.AddDataValidation("C2:C100", DataValidation.ListFrom("Lists!$A$1:$A$20"));     // the values in cells

DataValidation hours = DataValidation.Between(ValidationType.Number, 0, 24) with
{
    InputTitle = "Hours",
    InputMessage = "Hours worked that day, 0–24.",
    ErrorMessage = "A day has 24 hours.",
};

sheet.AddDataValidation("D2:D100", hours);
sheet.AddDataValidation("E2:E100", DataValidation.Compare(ComparisonOperator.GreaterThanOrEqual, new DateOnly(2026, 1, 1)));

foreach (DataValidationInfo rule in sheet.DataValidations)
{
    Console.WriteLine($"{rule.Type} on {rule.Ranges}: {rule.Formula1}");
}

await book.SaveAsync("timesheet.xlsx");
```

## Result

`timesheet.xlsx` in Excel:

![Data validation in Excel](result.png)

The console:

```text
list on B2:B100: "Open,Done,Cancelled"
list on C2:C100: Lists!$A$1:$A$20
decimal on D2:D100: 0
date on E2:E100: 46023
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 35-data-validation
```

The files are written to `artifacts/features/35-data-validation`. [All samples](../README.md)
