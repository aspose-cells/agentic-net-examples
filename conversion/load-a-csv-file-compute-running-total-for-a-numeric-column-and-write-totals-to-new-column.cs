// Title: Compute a running total for a numeric column in a CSV and save it as an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# calculate cumulative sum while converting CSV to XLSX | How to add a running total column to a CSV file using Aspose.Cells in .NET | C# code to read CSV with Aspose.Cells, compute running total, and export to Excel | Generate cumulative totals for a column when converting CSV to Excel with Aspose.Cells | Aspose.Cells example for processing numeric column and writing totals to new column
// Tags: cumulative column generation Aspose.Cells | CSV data aggregation with Aspose.Cells | export calculated totals to XLSX using Aspose.Cells | numeric column aggregation Aspose.Cells .NET | worksheet cells iteration for totals Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CsvRunningTotal
{
    // The sample loads a CSV file into an Aspose.Cells Workbook, assumes the numeric values are in the second column, optionally adds a header, iterates through each row to compute a running total, writes the cumulative sum to the adjacent column, and saves the result as an XLSX workbook, handling missing files and non‑numeric values gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: CsvRunningTotal <inputCsvPath> [outputExcelPath]");
                return;
            }

            string inputCsvPath = args[0];
            if (!File.Exists(inputCsvPath))
            {
                Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
                return;
            }

            string outputExcelPath;
            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputExcelPath = args[1];
            }
            else
            {
                // Default output file in the same directory as the input CSV
                string inputDir = Path.GetDirectoryName(inputCsvPath) ?? Directory.GetCurrentDirectory();
                outputExcelPath = Path.Combine(inputDir, "output.xlsx");
            }

            try
            {
                // Load the CSV file into a Workbook.
                // Aspose.Cells automatically detects CSV format based on the file extension.
                Workbook workbook = new Workbook(inputCsvPath);

                // Access the first worksheet (CSV data is loaded into the first sheet)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the column that contains the numeric values.
                // For this example we assume the numeric column is the second column (index 1, i.e., "B").
                // Adjust this index if your CSV has a different layout.
                const int numericColumnIndex = 1; // zero‑based index
                const int totalColumnIndex = numericColumnIndex + 1; // write totals to the next column

                // Optional: Write a header for the totals column if the first row is a header.
                // Detect if the first row contains non‑numeric data; if so, treat it as a header.
                bool firstRowIsHeader = false;
                object firstCellValue = cells[0, numericColumnIndex].Value;
                if (firstCellValue == null || !(firstCellValue is double) && !(firstCellValue is int) && !(firstCellValue is decimal))
                {
                    firstRowIsHeader = true;
                    cells[0, totalColumnIndex].PutValue("Running Total");
                }

                double runningTotal = 0.0;
                int startRow = firstRowIsHeader ? 1 : 0;
                int lastRow = cells.MaxDataRow; // last row that contains data

                for (int row = startRow; row <= lastRow; row++)
                {
                    object cellValue = cells[row, numericColumnIndex].Value;

                    // Try to convert the cell value to a double.
                    // If conversion fails, treat the value as zero and continue.
                    double numericValue = 0.0;
                    if (cellValue != null)
                    {
                        if (cellValue is double d)
                        {
                            numericValue = d;
                        }
                        else if (cellValue is int i)
                        {
                            numericValue = i;
                        }
                        else if (cellValue is decimal dec)
                        {
                            numericValue = (double)dec;
                        }
                        else
                        {
                            // Attempt parsing from string
                            if (double.TryParse(cellValue.ToString(), out double parsed))
                            {
                                numericValue = parsed;
                            }
                            else
                            {
                                Console.WriteLine($"Warning: Non‑numeric value at row {row + 1}, column {numericColumnIndex + 1}. Treated as 0.");
                            }
                        }
                    }

                    runningTotal += numericValue;
                    cells[row, totalColumnIndex].PutValue(runningTotal);
                }

                // Save the workbook to the desired output format (XLSX)
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully processed \"{inputCsvPath}\".");
                Console.WriteLine($"Running totals written to column {(char)('A' + totalColumnIndex)}.");
                Console.WriteLine($"Output saved as \"{outputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the CSV file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
