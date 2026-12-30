using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using AsposeRange = Aspose.Cells.Range;

namespace AddTotalsRowExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AddTotalsRowExample <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first sheet

                // Get or create the first table (ListObject) in the worksheet
                ListObject table;
                if (worksheet.ListObjects.Count > 0)
                {
                    table = worksheet.ListObjects[0];
                }
                else
                {
                    // No existing table – create one from the used range
                    AsposeRange usedRange = worksheet.Cells.MaxDisplayRange;
                    int index = worksheet.ListObjects.Add(
                        usedRange.FirstRow,
                        usedRange.FirstColumn,
                        usedRange.FirstRow + usedRange.RowCount - 1,
                        usedRange.FirstColumn + usedRange.ColumnCount - 1,
                        true);
                    table = worksheet.ListObjects[index];
                }

                // Determine the data range (excluding header)
                int dataStartRow = table.DataRange.FirstRow;
                int dataEndRow = table.DataRange.FirstRow + table.DataRange.RowCount - 1;
                int firstDataColumn = table.DataRange.FirstColumn;
                int lastDataColumn = table.DataRange.FirstColumn + table.DataRange.ColumnCount - 1;

                // Insert a new row after the data range to hold totals
                int totalsRowIndex = dataEndRow + 1;
                worksheet.Cells.InsertRows(totalsRowIndex, 1);

                // Iterate through each column to set SUM formulas where appropriate
                for (int col = firstDataColumn; col <= lastDataColumn; col++)
                {
                    Cell firstDataCell = worksheet.Cells[dataStartRow, col];
                    if (firstDataCell.Type == CellValueType.IsNumeric)
                    {
                        // Build column letter (e.g., "C")
                        string columnLetter = CellsHelper.CellIndexToName(0, col).Replace("1", "");
                        // Build SUM formula for the column
                        string sumFormula = $"=SUM({columnLetter}{dataStartRow + 1}:{columnLetter}{dataEndRow + 1})";
                        // Assign the formula to the totals row cell
                        worksheet.Cells[totalsRowIndex, col].Formula = sumFormula;
                    }
                    else
                    {
                        // Clear any existing value for non‑numeric columns
                        worksheet.Cells[totalsRowIndex, col].Value = string.Empty;
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully added totals row and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}