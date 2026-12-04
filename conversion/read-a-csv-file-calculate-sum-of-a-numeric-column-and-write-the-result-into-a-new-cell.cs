// Title: C# example: sum values of a CSV column and write the total to a new cell using Aspose.Cells, then save as XLSX
// Common Searches: Aspose.Cells C# calculate sum of a specific CSV column by header name | How to write the total of a numeric CSV column to the next row with Aspose.Cells | C# load CSV with Aspose.Cells and export summed column to an Excel file | Sum column values in CSV and add a label using Aspose.Cells workbook in .NET | Aspose.Cells .NET read CSV column index and append aggregate result
// Tags: aggregate numeric values using Aspose.Cells | CSV to XLSX conversion with aggregated results | header‑based column identification Aspose.Cells | write total to worksheet cell Aspose.Cells | load CSV with LoadOptions LoadFormat.Csv

using System;
using System.IO;
using Aspose.Cells;

namespace CsvSumExample
{
    // The program loads a CSV file into an Aspose.Cells Workbook, determines the target column by header name or zero‑based index, calculates the sum of its numeric values (including numbers stored as text), writes the sum and a "Sum" label to the row below the last data entry, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CsvSumExample <csvFilePath> <columnNameOrIndex>");
                Console.WriteLine("Example: CsvSumExample data.csv Amount");
                return;
            }

            string csvPath = args[0];
            string columnIdentifier = args[1]; // can be a name (e.g., \"Amount\") or zero‑based index (e.g., \"2\")

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // Load CSV into a workbook. Aspose.Cells automatically detects CSV format.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // Access the first worksheet (CSV is loaded into a single sheet)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the target column index
                int targetColumnIndex = -1;
                if (int.TryParse(columnIdentifier, out int parsedIndex))
                {
                    // Identifier is a numeric index
                    targetColumnIndex = parsedIndex;
                }
                else
                {
                    // Identifier is a column header name – search the first row
                    int maxColumn = cells.MaxDataColumn;
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell headerCell = cells[0, col];
                        if (headerCell != null && headerCell.Type == CellValueType.IsString)
                        {
                            if (string.Equals(headerCell.StringValue.Trim(), columnIdentifier, StringComparison.OrdinalIgnoreCase))
                            {
                                targetColumnIndex = col;
                                break;
                            }
                        }
                    }

                    if (targetColumnIndex == -1)
                    {
                        Console.WriteLine($"Error: Column name '{columnIdentifier}' not found in header row.");
                        return;
                    }
                }

                // Calculate the sum of the numeric values in the target column (skip header row)
                double sum = 0.0;
                int firstDataRow = 1; // assuming row 0 is header
                int maxDataRow = cells.MaxDataRow;

                for (int row = firstDataRow; row <= maxDataRow; row++)
                {
                    Cell cell = cells[row, targetColumnIndex];
                    if (cell == null)
                        continue;

                    // Try to get numeric value; ignore non‑numeric cells
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        sum += cell.DoubleValue;
                    }
                    else if (cell.Type == CellValueType.IsString)
                    {
                        // Attempt to parse string as double (handles numbers stored as text)
                        if (double.TryParse(cell.StringValue, out double parsedValue))
                        {
                            sum += parsedValue;
                        }
                    }
                }

                // Write the sum into a new cell just below the last data row in the same column
                int resultRow = maxDataRow + 1;
                cells[resultRow, targetColumnIndex].PutValue(sum);

                // Optionally, write a label in the adjacent column for clarity
                cells[resultRow, targetColumnIndex - 1].PutValue("Sum");

                // Save the workbook as an XLSX file
                string outputPath = Path.Combine(Path.GetDirectoryName(csvPath) ?? "", "output.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Sum of column '{columnIdentifier}' (index {targetColumnIndex}) = {sum}");
                Console.WriteLine($"Result written to cell {cells[resultRow, targetColumnIndex].Name} in '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the CSV file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
