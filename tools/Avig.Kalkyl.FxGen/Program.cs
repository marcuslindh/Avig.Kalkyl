using Avig.Kalkyl.FxGen;

// Finds the repository from the working folder or the program's own, and writes the methods.
if (FxGenerator.TryFindRoot(Directory.GetCurrentDirectory(), out string root) == false && FxGenerator.TryFindRoot(AppContext.BaseDirectory, out root) == false)
{
    Console.Error.WriteLine("Run this inside the Avig.Kalkyl repository.");

    return 1;
}

string table = File.ReadAllText(Path.Combine(root, FxGenerator.TablePath));
string output = Path.Combine(root, FxGenerator.OutputPath);
File.WriteAllText(output, FxGenerator.Generate(table), new System.Text.UTF8Encoding(false));
Console.WriteLine($"Wrote {output}");
string formulaTable = Path.Combine(root, FxGenerator.FormulaTablePath);
File.WriteAllText(formulaTable, FxGenerator.GenerateFormulaTable(table), new System.Text.UTF8Encoding(false));
Console.WriteLine($"Wrote {formulaTable}");

return 0;
