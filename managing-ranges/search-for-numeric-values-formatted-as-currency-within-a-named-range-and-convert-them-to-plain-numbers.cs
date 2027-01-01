using System;
using System.IO;
using Aspose.Cells;

namespace CurrencyRangeProcessor
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";
            const string namedRange = "CurrencyRange";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range (use GetRangeByName in newer API versions)
                Aspose.Cells.Range range = workbook.Worksheets.GetRangeByName(namedRange);
                if (range == null)
                {
                    Console.WriteLine($"Error: Named range \"{namedRange}\" not found in the workbook.");
                    return;
                }

                Worksheet sheet = range.Worksheet;

                int firstRow = range.FirstRow;
                int firstColumn = range.FirstColumn;
                int rowCount = range.RowCount;
                int columnCount = range.ColumnCount;

                Console.WriteLine($"Processing range \"{namedRange}\" on sheet \"{sheet.Name}\" ({rowCount} rows x {columnCount} columns).");

                // Iterate through each cell in the range
                for (int i = 0; i < rowCount; i++)
                {
                    for (int j = 0; j < columnCount; j++)
                    {
                        int rowIndex = firstRow + i;
                        int colIndex = firstColumn + j;
                        Cell cell = sheet.Cells[rowIndex, colIndex];

                        try
                        {
                            // Skip empty cells
                            if (cell.Value == null)
                                continue;

                            // Process only numeric cells
                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                bool isCurrency = false;

                                // Check built‑in number format indexes that represent currency (common range 164‑175)
                                int builtInNumber = cell.GetStyle().Number;
                                if (builtInNumber >= 164 && builtInNumber <= 175)
                                    isCurrency = true;

                                // Fallback: examine custom format string for currency symbols
                                if (!isCurrency)
                                {
                                    string fmt = cell.GetStyle().Custom;
                                    if (!string.IsNullOrEmpty(fmt) &&
                                        (fmt.Contains("$") || fmt.Contains("€") || fmt.Contains("£") || fmt.Contains("¥")))
                                    {
                                        isCurrency = true;
                                    }
                                }

                                if (isCurrency)
                                {
                                    double numericValue = cell.DoubleValue;

                                    // Write plain number back to the cell
                                    cell.PutValue(numericValue);

                                    // Reset style to General
                                    Style plainStyle = cell.GetStyle();
                                    plainStyle.Number = 0; // 0 = General
                                    plainStyle.Custom = string.Empty;
                                    cell.SetStyle(plainStyle);

                                    Console.WriteLine($"Converted cell {cell.Name} to plain number {numericValue}.");
                                }
                            }
                        }
                        catch (Exception cellEx)
                        {
                            Console.WriteLine($"Warning: Failed to process cell {cell.Name}. {cellEx.Message}");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}