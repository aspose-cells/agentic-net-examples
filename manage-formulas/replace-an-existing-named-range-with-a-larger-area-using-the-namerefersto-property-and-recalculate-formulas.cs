// Title: Expanding an existing named range and recalculating formulas with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change named range RefersTo to a larger range | Aspose.Cells update named range area and recalculate workbook formulas | How to programmatically resize a named range in an Excel workbook using Aspose.Cells | Aspose.Cells calculate formulas after modifying a named range | Replace named range A1:A3 with A1:B5 using Aspose.Cells .NET
// Tags: Name.RefersTo property update Aspose.Cells | expand named range Aspose.Cells C# | Workbook.CalculateFormula after range change | dynamic named range resizing Excel .NET | modify named range area programmatically

using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceNamedRangeDemo
{
    // The example loads an Excel workbook, ensures a named range exists, updates its RefersTo from a small area (A1:A3) to a larger area (A1:B5), populates any new cells, creates a SUM formula referencing the range if needed, recalculates all formulas, and saves the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // assume the named range is on the first sheet

                // Name of the range we want to replace
                const string rangeName = "MyRange";

                // Retrieve the named range; create it if it does not exist (for demo purposes)
                Name name = workbook.Worksheets.Names[rangeName];
                if (name == null)
                {
                    Console.WriteLine($"Named range \"{rangeName}\" not found. Creating a default range.");
                    int idx = workbook.Worksheets.Names.Add(rangeName);
                    name = workbook.Worksheets.Names[idx];
                    // Initial small area (A1:A3)
                    name.RefersTo = $"={sheet.Name}!$A$1:$A$3";

                    // Populate the initial area with sample data
                    sheet.Cells["A1"].PutValue(10);
                    sheet.Cells["A2"].PutValue(20);
                    sheet.Cells["A3"].PutValue(30);
                }

                // Display the original RefersTo value
                Console.WriteLine($"Original RefersTo for \"{rangeName}\": {name.RefersTo}");

                // Define the new, larger area (e.g., A1:B5)
                string newRefersTo = $"={sheet.Name}!$A$1:$B$5";

                // Replace the existing named range with the larger area
                name.RefersTo = newRefersTo;
                Console.WriteLine($"Updated RefersTo for \"{rangeName}\": {name.RefersTo}");

                // Optionally, fill the new cells with sample data if they are empty
                for (int row = 0; row < 5; row++) // rows 0‑4 correspond to A1:B5
                {
                    for (int col = 0; col < 2; col++) // columns 0‑1 correspond to A and B
                    {
                        Cell cell = sheet.Cells[row, col];
                        if (cell.Type == CellValueType.IsNull)
                        {
                            // Simple example: value = row index * 10 + column index
                            cell.PutValue(row * 10 + col);
                        }
                    }
                }

                // Ensure there is a formula that uses the named range; create one if missing
                const string formulaCellAddress = "C1";
                Cell formulaCell = sheet.Cells[formulaCellAddress];
                if (string.IsNullOrEmpty(formulaCell.Formula))
                {
                    // Example formula: sum of the named range
                    formulaCell.Formula = $"=SUM({rangeName})";
                    Console.WriteLine($"Created formula in {formulaCellAddress}: {formulaCell.Formula}");
                }

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Display the result of the formula after recalculation
                Console.WriteLine($"Value of {formulaCellAddress} after recalculation: {formulaCell.Value}");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
