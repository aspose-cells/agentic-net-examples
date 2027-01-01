// Title: Compute average of numeric cells per column and add a summary row using the Aspose.Cells Columns enumerator in C#
// Common Searches: Aspose.Cells C# calculate column average and write result to a new row | How to iterate over Cells.Columns to get averages in an Excel worksheet with Aspose.Cells | Add a summary row with average values for each column in a .xlsx file using Aspose.Cells .NET | C# code to compute numeric column averages and format them with two decimal places in Aspose.Cells | Using Column.Index and MaxDataRow to summarize numeric data in an Aspose.Cells workbook
// Tags: calculate column averages Aspose.Cells | write summary row Excel C# | enumerate Columns collection Aspose.Cells | numeric cell aggregation Aspose.Cells | format average cells two decimal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AveragePerColumn
{
    // The example loads an Excel workbook, determines the last populated row and column, then iterates through each column via the Cells.Columns collection. For each column it sums numeric cell values, computes the average, and writes the result to a new summary row below the data. The averages are formatted with a two‑decimal number style, and a bold "Average" label is added in the first column before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            // Adjust these paths as needed. The program will throw if the input file does not exist.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (index 0). Change if another sheet is required.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the last row that contains data.
                // MaxDataRow returns the zero‑based index of the last row that has data.
                int lastDataRow = cells.MaxDataRow;

                // Determine the last column that contains data.
                // MaxDataColumn returns the zero‑based index of the last column that has data.
                int lastDataColumn = cells.MaxDataColumn;

                // The row where we will write the averages (one row after the data).
                int summaryRowIndex = lastDataRow + 1;

                // Enumerate each column using the Columns collection.
                // Columns is a collection of Column objects that can be iterated.
                foreach (Column column in cells.Columns)
                {
                    int colIndex = column.Index;

                    // Stop when we have processed all columns that contain data.
                    if (colIndex > lastDataColumn)
                        break;

                    double sum = 0.0;
                    int count = 0;

                    // Iterate through each row in the current column up to the last data row.
                    for (int row = 0; row <= lastDataRow; row++)
                    {
                        Cell cell = cells[row, colIndex];

                        // Consider only numeric cells.
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            sum += cell.DoubleValue;
                            count++;
                        }
                    }

                    // Compute average if there is at least one numeric value.
                    double average = count > 0 ? sum / count : double.NaN;

                    // Write the average into the summary row.
                    // If there were no numeric cells, write an empty string.
                    Cell summaryCell = cells[summaryRowIndex, colIndex];
                    if (count > 0)
                    {
                        summaryCell.PutValue(average);
                        // Optionally format the cell as a number with two decimal places.
                        Style style = summaryCell.GetStyle();
                        style.Number = 2; // 2 = "0.00"
                        summaryCell.SetStyle(style);
                    }
                    else
                    {
                        summaryCell.PutValue(string.Empty);
                    }

                    // Optional: write a label in the first column of the summary row.
                    if (colIndex == 0)
                    {
                        Cell labelCell = cells[summaryRowIndex, 0];
                        labelCell.PutValue("Average");
                        Style labelStyle = labelCell.GetStyle();
                        labelStyle.Font.IsBold = true;
                        labelCell.SetStyle(labelStyle);
                    }
                }

                // Save the workbook with the new summary row.
                workbook.Save(outputPath);
                Console.WriteLine($"Average calculation completed. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
