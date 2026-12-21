// Title: Export an Excel workbook to CSV with two‑decimal rounding of numeric values in C# using Aspose.Cells
// Common Searches: C# Aspose.Cells export workbook to CSV with two decimal places | How to apply two‑decimal number format before saving as CSV using Aspose.Cells | Save .xlsx as .csv preserving numeric formatting with Aspose.Cells .NET | Aspose.Cells TxtSaveOptions DisplayStyle for CSV rounding numbers | Round numeric cells to 2 decimals when converting Excel to CSV in C#
// Tags: Aspose.Cells CSV export with numeric style | C# two decimal number formatting Aspose.Cells | TxtSaveOptions DisplayStyle CSV Aspose.Cells | apply number format to cells before CSV save | workbook to CSV conversion .NET Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToCsv
{
    // The example loads an .xlsx workbook, applies a two‑decimal number style to all numeric cells, configures TxtSaveOptions with CSV format, comma separator, and DisplayStyle to write formatted values, ensures the output folder exists, and saves the workbook as a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.csv";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range of the worksheet.
                // MaxDisplayRange may return Aspose.Cells.Range; use its properties to get bounds.
                Aspose.Cells.Range maxRange = cells.MaxDisplayRange;
                int startRow = maxRange.FirstRow;
                int endRow = maxRange.FirstRow + maxRange.RowCount - 1;
                int startCol = maxRange.FirstColumn;
                int endCol = maxRange.FirstColumn + maxRange.ColumnCount - 1;

                // Apply a number format with two decimal places to all numeric cells.
                Style numericStyle = workbook.CreateStyle();
                numericStyle.Number = 2; // Two decimal places.

                for (int row = startRow; row <= endRow; row++)
                {
                    for (int col = startCol; col <= endCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            // Apply the style to the numeric cell.
                            cell.SetStyle(numericStyle);
                        }
                    }
                }

                // Configure CSV (text) save options.
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',', // Standard CSV separator.
                    // Use the displayed (formatted) value so that the two‑decimal formatting is respected.
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as CSV.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to CSV with two‑decimal rounding: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
