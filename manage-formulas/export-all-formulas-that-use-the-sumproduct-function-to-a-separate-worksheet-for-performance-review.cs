using System;
using System.IO;
using Aspose.Cells;

namespace SumProductExporter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: SumProductExporter <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_SumProductReview.xlsx");

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                const string reviewSheetName = "SUMPRODUCT Review";

                // Remove existing review sheet if it exists
                int existingIndex = -1;
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    if (workbook.Worksheets[i].Name.Equals(reviewSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        existingIndex = i;
                        break;
                    }
                }

                if (existingIndex != -1)
                {
                    workbook.Worksheets.RemoveAt(existingIndex);
                }

                // Add a new worksheet for the review (newer API returns Worksheet)
                Worksheet reviewSheet = workbook.Worksheets.Add(reviewSheetName);
                int reviewSheetIndex = reviewSheet.Index;

                // Write header row
                reviewSheet.Cells[0, 0].PutValue("Source Sheet");
                reviewSheet.Cells[0, 1].PutValue("Cell Address");
                reviewSheet.Cells[0, 2].PutValue("Formula");
                reviewSheet.Cells[0, 3].PutValue("Current Value");

                int outputRow = 1;

                // Iterate through all worksheets except the review sheet
                for (int wsIdx = 0; wsIdx < workbook.Worksheets.Count; wsIdx++)
                {
                    if (wsIdx == reviewSheetIndex) continue; // skip the review sheet itself

                    Worksheet ws = workbook.Worksheets[wsIdx];
                    Cells cells = ws.Cells;

                    // Enumerate all cells that contain data
                    foreach (Cell cell in cells)
                    {
                        // Check if the cell contains a SUMPRODUCT formula
                        if (cell.IsFormula &&
                            !string.IsNullOrEmpty(cell.Formula) &&
                            cell.Formula.IndexOf("SUMPRODUCT", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            // Export details to the review sheet
                            reviewSheet.Cells[outputRow, 0].PutValue(ws.Name);
                            reviewSheet.Cells[outputRow, 1].PutValue(cell.Name); // e.g., "B5"
                            reviewSheet.Cells[outputRow, 2].PutValue(cell.Formula);
                            reviewSheet.Cells[outputRow, 3].PutValue(cell.Value);
                            outputRow++;
                        }
                    }
                }

                // If no formulas were found, inform the user
                if (outputRow == 1)
                {
                    Console.WriteLine("No SUMPRODUCT formulas were found in the workbook.");
                }
                else
                {
                    // Auto‑fit columns for better readability
                    reviewSheet.AutoFitColumns();

                    // Ensure the output directory exists
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Export completed. Review worksheet saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}