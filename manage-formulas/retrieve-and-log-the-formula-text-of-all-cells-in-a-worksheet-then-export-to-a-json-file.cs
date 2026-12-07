// Title: C# code to extract every formula from an Excel worksheet and export them to a JSON file using Aspose.Cells
// Common Searches: C# Aspose.Cells read all formulas from a worksheet and output to JSON | how to list cell formulas and save as JSON using Aspose.Cells .NET | export Excel formula strings to a JSON file with Aspose.Cells in C# | retrieve formula text from the used range in Aspose.Cells and write to a file | Aspose.Cells iterate cells and get formula property for JSON export
// Tags: extract formulas Aspose.Cells C# | serialize cell formulas to JSON | iterate used range Aspose.Cells | write formulas.json Aspose.Cells | log formula address console Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsFormulaExport
{
    // Simple DTO to hold cell address and its formula text
    // The sample loads a workbook with Aspose.Cells, scans the used rows and columns of the first worksheet, detects cells where IsFormula is true, logs each cell address and its formula, collects these pairs into a list, serializes the list to an indented JSON document, and writes the result to a file named formulas.json in the same folder as the source workbook.
    public class CellFormulaInfo
    {
        public string Address { get; set; }
        public string Formula { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default file name in the executable directory
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            }

            // Verify that the file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet (index 0). Adjust if needed.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Prepare a list to collect formula information
                List<CellFormulaInfo> formulas = new List<CellFormulaInfo>();

                // Determine the used range to avoid iterating over the entire sheet
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null)
                            continue;

                        // Check if the cell contains a formula
                        if (cell.IsFormula)
                        {
                            string address = cells[row, col].Name; // e.g., "A1"
                            string formula = cell.Formula; // formula text as stored in the cell

                            // Log to console
                            Console.WriteLine($"Cell {address} has formula: {formula}");

                            // Add to collection
                            formulas.Add(new CellFormulaInfo
                            {
                                Address = address,
                                Formula = formula
                            });
                        }
                    }
                }

                // Serialize the collection to JSON
                string jsonOutput = JsonSerializer.Serialize(formulas, new JsonSerializerOptions
                {
                    WriteIndented = true
                });

                // Determine output path (same folder as input, named formulas.json)
                string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? AppDomain.CurrentDomain.BaseDirectory,
                                                "formulas.json");

                // Write JSON to file
                File.WriteAllText(outputPath, jsonOutput);
                Console.WriteLine($"Formula data successfully exported to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
