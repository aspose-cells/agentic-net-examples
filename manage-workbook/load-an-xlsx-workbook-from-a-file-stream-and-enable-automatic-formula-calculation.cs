// Title: Load an XLSX workbook from a FileStream and enable automatic formula calculation using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load Excel file from FileStream and calculate formulas | Set workbook calculation mode to Automatic after opening XLSX with Aspose.Cells | Force full formula recalculation on a workbook loaded from a stream using Aspose.Cells | Save an Excel workbook with evaluated formulas to a new file using Aspose.Cells in .NET | Retrieve first formula cell value after loading XLSX via read‑only stream with Aspose.Cells
// Tags: file stream workbook loading Aspose.Cells | automatic calculation mode Aspose.Cells | full formula recalculation C# Aspose.Cells | saving calculated workbook Aspose.Cells | read‑only Excel stream processing Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaDemo
{
    // The example opens an XLSX file through a read‑only FileStream, loads it into an Aspose.Cells Workbook, explicitly sets the calculation mode to Automatic, optionally forces a full formula recalculation, displays the first formula cell's evaluated value, and saves the workbook with the calculated results to a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsFormulaDemo <path-to-input-xlsx>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            try
            {
                // Open the XLSX file as a read‑only stream
                using (FileStream stream = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
                {
                    // Load the workbook from the stream
                    Workbook workbook = new Workbook(stream);

                    // Enable automatic formula calculation
                    // This sets the calculation mode to Automatic (the default) but we set it explicitly
                    workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                    // Optionally force a full calculation now
                    workbook.CalculateFormula();

                    // Demonstrate that formulas have been evaluated by printing a few cell values
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Find the first cell that contains a formula (for demo purposes)
                    bool formulaFound = false;
                    for (int row = 0; row < cells.MaxDataRow + 1 && !formulaFound; row++)
                    {
                        for (int col = 0; col < cells.MaxDataColumn + 1 && !formulaFound; col++)
                        {
                            Cell cell = cells[row, col];
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                Console.WriteLine($"Cell {cell.Name} contains formula \"{cell.Formula}\" and evaluated value \"{cell.Value}\"");
                                formulaFound = true;
                            }
                        }
                    }

                    if (!formulaFound)
                    {
                        Console.WriteLine("No formulas were found in the first worksheet.");
                    }

                    // Save the workbook to a new file to verify that calculated values are persisted
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(inputPath) + "_Calculated.xlsx");

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved with calculated values to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
