// Title: Load an XLSB workbook and list all Power Query formulas with Aspose.Cells for .NET (C#)
// Common Searches: how to read Power Query formulas from an XLSB file using Aspose.Cells C# | Aspose.Cells enumerate PowerQueryFormulaCollection in a binary Excel workbook | C# code to extract DataMashup Power Query definitions from .xlsb | list Power Query formula items from XLSB using Aspose.Cells library | retrieve Power Query mashup details from an XLSB workbook in .NET
// Tags: XLSB PowerQueryFormulaCollection enumeration | Aspose.Cells DataMashup extraction C# | list Power Query formulas Aspose.Cells | extract Power Query definitions from binary workbook | enumerate Power Query items using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

// The example loads an XLSB workbook with Aspose.Cells, checks for a DataMashup section, obtains the PowerQueryFormulaCollection, and iterates through each Power Query formula and its items, printing details such as name, group, type, description, definition, and item values.
class Program
{
    static void Main(string[] args)
    {
        // Determine the XLSB file to load.
        string filePath = args.Length > 0 ? args[0] : "input.xlsb";

        if (!System.IO.File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found -> {filePath}");
            return;
        }

        try
        {
            // Load the workbook (XLSB format is automatically detected).
            Workbook workbook = new Workbook(filePath);

            // Access the mashup data that contains Power Query information.
            DataMashup mashup = workbook.DataMashup;
            if (mashup == null)
            {
                Console.WriteLine("The workbook does not contain any DataMashup information.");
                return;
            }

            // Retrieve the collection of Power Query formulas.
            PowerQueryFormulaCollection formulas = mashup.PowerQueryFormulas;

            Console.WriteLine($"Number of Power Query formulas: {formulas.Count}");

            // Enumerate each formula and display its details.
            for (int i = 0; i < formulas.Count; i++)
            {
                PowerQueryFormula formula = formulas[i];
                Console.WriteLine($"\nFormula #{i + 1}:");
                Console.WriteLine($"  Name               : {formula.Name}");
                Console.WriteLine($"  GroupName          : {formula.GroupName}");
                Console.WriteLine($"  Type               : {formula.Type}");
                Console.WriteLine($"  Description        : {formula.Description}");
                Console.WriteLine($"  FormulaDefinition  : {formula.FormulaDefinition}");
                Console.WriteLine($"  Items count        : {formula.PowerQueryFormulaItems.Count}");

                // Optionally list each item within the formula.
                for (int j = 0; j < formula.PowerQueryFormulaItems.Count; j++)
                {
                    var item = formula.PowerQueryFormulaItems[j];
                    Console.WriteLine($"    Item {j + 1}:");
                    Console.WriteLine($"      Name      : {item.Name}");
                    Console.WriteLine($"      ItemType  : {item.ItemType}");
                    Console.WriteLine($"      TextValue : {item.TextValue}");
                    Console.WriteLine($"      Value     : {item.Value}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
