# Passwords

`Workbook.Password` encrypts the file as Excel 365 does (Agile encryption): Excel asks for the password to
open it. `OpenAsync` with the password opens such a file, also one encrypted by Excel 2007. `Protection`
locks the workbook's structure, so that no sheets are added, removed or renamed.

The sample starts from `budget.xlsx`, a small budget.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    return;
}

book.Protection = new WorkbookProtection { Password = "structure" };   // no sheets added, removed or renamed

book.Password = "open sesame";                      // the file is encrypted: Excel asks for this to open it
await book.SaveAsync("budget-locked.xlsx");

Result<Workbook> locked = await Workbook.OpenAsync("budget-locked.xlsx");
Console.WriteLine($"Without the password: {locked.ErrorKind()}");

Result<Workbook> wrong = await Workbook.OpenAsync("budget-locked.xlsx", "guess");
Console.WriteLine($"With a wrong one: {wrong.Status}");

if ((await Workbook.OpenAsync("budget-locked.xlsx", "open sesame")).IsFailure(out error, out _, out Workbook? again) == true)
{
    Console.WriteLine(error);

    return;
}

Console.WriteLine($"With the right one: {again.Sheets[0]["B14"].Value}");
again.Password = null;                              // saved without a password from now on
await again.SaveAsync("budget-open.xlsx");
```

## Result

The console:

```text
Without the password: PasswordProtected
With a wrong one: Forbidden
With the right one: 73000
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 34-passwords
```

The files are written to `artifacts/features/34-passwords`. [All samples](../README.md)
