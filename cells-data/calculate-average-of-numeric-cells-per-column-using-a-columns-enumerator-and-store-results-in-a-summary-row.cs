using System;
using Aspose.Cells;

namespace AveragePerColumn
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Adjust as needed.
            string inputPath = "input.xlsx";
            // Path to the output Excel file.
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                // Use the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the range of data.
                int maxDataRow = cells.MaxDataRow;      // zero‑based index of the last row containing data
                int maxDataColumn = cells.MaxDataColumn; // zero‑based index of the last column containing data

                // Row where the summary (averages) will be written.
                int summaryRow = maxDataRow + 1;

                // Optional: write a label in the first column of the summary row.
                cells[summaryRow, 0].PutValue("Average");

                // Iterate over each column using the Columns enumerator.
                foreach (Column column in cells.Columns)
                {
                    int colIndex = column.Index;

                    // Skip columns beyond the data range.
                    if (colIndex > maxDataColumn)
                        continue;

                    double sum = 0.0;
                    int numericCount = 0;

                    // Scan all rows that contain data.
                    for (int row = 0; row <= maxDataRow; row++)
                    {
                        Cell cell = cells[row, colIndex];
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            sum += cell.DoubleValue;
                            numericCount++;
                        }
                    }

                    // If there are numeric cells, compute the average and store it.
                    if (numericCount > 0)
                    {
                        double average = sum / numericCount;
                        Cell avgCell = cells[summaryRow, colIndex];
                        avgCell.PutValue(average);
                        // Format the average with two decimal places.
                        Style style = avgCell.GetStyle();
                        style.Number = 2; // 2 decimal places
                        avgCell.SetStyle(style);
                    }
                }

                // Save the workbook with the summary row.
                workbook.Save(outputPath);
                Console.WriteLine($"Average per column calculated successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}