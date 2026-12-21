// Title: Load a CSV containing formulas with Aspose.Cells for .NET and keep formulas functional without using LoadDataOnly
// Common Searches: Aspose.Cells C# load CSV file that contains formulas and evaluate them | How to enable formula parsing when importing CSV using TxtLoadOptions in Aspose.Cells | Convert CSV with embedded Excel formulas to XLSX using Aspose.Cells without losing formulas | Calculate cell formulas after loading a CSV workbook with Aspose.Cells .NET | Preserve and evaluate formulas in CSV to Excel conversion using Aspose.Cells API
// Tags: load CSV with formulas Aspose.Cells | TxtLoadOptions HasFormula property | Workbook.CalculateFormula method | CSV to XLSX conversion preserving formulas | disable LoadDataOnly flag Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a temporary CSV that includes formula cells, configures TxtLoadOptions with HasFormula enabled, loads the CSV into an Aspose.Cells Workbook without the LoadDataOnly flag, forces formula evaluation using CalculateFormula, reads the formula and its computed value from cell C2, and saves the result as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Determine CSV file path
        string csvPath;
        if (args.Length > 0 && File.Exists(args[0]))
        {
            csvPath = args[0];
        }
        else
        {
            // Create a temporary CSV file with formulas for demonstration
            csvPath = Path.Combine(Path.GetTempPath(), "FormulaDemo.csv");
            CreateSampleCsv(csvPath);
            Console.WriteLine($"Sample CSV created at: {csvPath}");
        }

        // Configure load options to recognize formulas in the CSV
        TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
        {
            Separator = ',',      // Standard comma separator
            HasFormula = true,    // Enable formula parsing
            HasTextQualifier = false // No text qualifiers in our sample
        };

        try
        {
            // Load the CSV into a workbook using the options above
            Workbook workbook = new Workbook(csvPath, loadOptions);

            // Ensure formulas are calculated
            workbook.CalculateFormula();

            // Access a cell that contains a formula to verify it worked
            Worksheet sheet = workbook.Worksheets[0];
            Cell formulaCell = sheet.Cells["C2"]; // Expected to contain =A2+B2
            Console.WriteLine($"Formula in C2: {formulaCell.Formula}");
            Console.WriteLine($"Calculated value in C2: {formulaCell.Value}");

            // Save the workbook to an XLSX file
            string outputPath = Path.Combine(Path.GetDirectoryName(csvPath) ?? ".", "FormulaDemo_Output.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the CSV file:");
            Console.WriteLine(ex.Message);
        }
    }

    private static void CreateSampleCsv(string filePath)
    {
        string[] lines =
        {
            "A,B,C",
            "10,20,=A2+B2",
            "5,7,=A3+B3"
        };
        File.WriteAllLines(filePath, lines);
    }
}
