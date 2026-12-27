using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExportIfErrorFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ExportIfErrorFormulas <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_IfErrorReview.xlsx");

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold IFERROR formula details
                var ifErrorFormulas = new List<(string SheetName, string CellName, string Formula)>();

                // Scan each worksheet for IFERROR formulas
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Skip empty sheets
                    if (maxRow < 0 || maxCol < 0) continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell.IsFormula)
                            {
                                string formula = cell.Formula;
                                if (!string.IsNullOrEmpty(formula) &&
                                    formula.IndexOf("IFERROR", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    string address = cell.Name; // e.g., "B2"
                                    ifErrorFormulas.Add((sheet.Name, address, formula));
                                }
                            }
                        }
                    }
                }

                // Create or clear the review worksheet
                const string reviewSheetName = "IFERROR Review";
                Worksheet reviewSheet = null;

                // Find existing sheet by name
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals(reviewSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        reviewSheet = ws;
                        break;
                    }
                }

                if (reviewSheet != null)
                {
                    // Clear existing content
                    reviewSheet.Cells.Clear();
                }
                else
                {
                    // Add a new worksheet with the desired name
                    reviewSheet = workbook.Worksheets.Add(reviewSheetName);
                }

                // Write header row
                Cells reviewCells = reviewSheet.Cells;
                reviewCells["A1"].PutValue("Source Sheet");
                reviewCells["B1"].PutValue("Cell Address");
                reviewCells["C1"].PutValue("Formula");

                // Populate the review sheet with collected data
                int currentRow = 1; // zero‑based index; row 1 is the second row
                foreach (var entry in ifErrorFormulas)
                {
                    reviewCells[currentRow, 0].PutValue(entry.SheetName);
                    reviewCells[currentRow, 1].PutValue(entry.CellName);
                    reviewCells[currentRow, 2].PutValue(entry.Formula);
                    currentRow++;
                }

                // Auto‑fit columns for readability
                reviewSheet.AutoFitColumns();

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Export completed. Review worksheet saved to \"{outputPath}\".");
                Console.WriteLine($"Total IFERROR formulas found: {ifErrorFormulas.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}