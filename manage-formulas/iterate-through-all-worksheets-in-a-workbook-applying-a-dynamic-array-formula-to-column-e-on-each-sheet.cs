// Title: Apply an Excel SORT dynamic array formula to column E on every worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to set a SORT dynamic array formula in column E for all sheets with Aspose.Cells C# | Aspose.Cells iterate through worksheets and add Excel dynamic array formula programmatically | C# code to assign Excel SORT function to each worksheet column E using Aspose.Cells | determine last populated row and apply dynamic array formula with Aspose.Cells .NET | recalculate all formulas after inserting a dynamic array in an Aspose.Cells workbook
// Tags: dynamic array formula assignment Aspose.Cells | Excel SORT function via Aspose.Cells C# | worksheet enumeration Aspose.Cells .NET | last populated row detection Aspose.Cells | formula recalculation Aspose.Cells workbook

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, loops through each worksheet, finds the last data row, builds a source range for column A, assigns a SORT dynamic array formula to cell E2, forces a full formula recalculation, and saves the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath;

        if (args.Length >= 1)
        {
            inputPath = args[0];
            outputPath = args.Length >= 2
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output_" + Path.GetFileName(inputPath));
        }
        else
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the last row that contains data in the worksheet
                int lastDataRow = sheet.Cells.MaxDataRow; // zero‑based index

                // If there is no data, skip this sheet
                if (lastDataRow < 1) // assuming header in row 1
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no data rows. Skipping.");
                    continue;
                }

                // Build the source range for the dynamic array formula.
                // Example: sort all values in column A starting from row 2 to the last data row.
                // Excel R1C1 style is not required; A1 style is sufficient.
                string sourceRange = $"\"{sheet.Name}\"!A2:A{lastDataRow + 1}";

                // Dynamic array formula using Excel's SORT function.
                // The formula will spill results down column E starting at E2.
                string dynamicArrayFormula = $"=SORT({sourceRange})";

                // Apply the formula to cell E2 of the current worksheet.
                sheet.Cells["E2"].Formula = dynamicArrayFormula;

                Console.WriteLine($"Applied dynamic array formula to sheet \"{sheet.Name}\": {dynamicArrayFormula}");
            }

            // Recalculate all formulas in the workbook
            workbook.CalculateFormula();

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
