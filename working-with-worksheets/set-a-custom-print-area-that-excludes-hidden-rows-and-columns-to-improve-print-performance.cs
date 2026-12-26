using System;
using System.IO;
using Aspose.Cells;

namespace SetCustomPrintArea
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook (if it exists). If not, we will create a new workbook.
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data...");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate some sample data (A1 to E10)
                    for (int row = 0; row < 10; row++)
                    {
                        for (int col = 0; col < 5; col++)
                        {
                            ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide some rows and columns to simulate a realistic scenario
                // Hide rows 3 and 4 (zero‑based indices 2 and 3)
                worksheet.Cells.Rows[2].IsHidden = true;
                worksheet.Cells.Rows[3].IsHidden = true;

                // Hide columns B and D (zero‑based indices 1 and 3)
                worksheet.Cells.Columns[1].IsHidden = true;
                worksheet.Cells.Columns[3].IsHidden = true;

                // Determine the visible print area (excluding hidden rows/columns)
                string printArea = GetVisiblePrintArea(worksheet);
                if (string.IsNullOrEmpty(printArea))
                {
                    Console.WriteLine("No visible cells found. Skipping print area assignment.");
                }
                else
                {
                    // Assign the custom print area
                    worksheet.PageSetup.PrintArea = printArea;
                    Console.WriteLine($"Custom print area set to: {printArea}");
                }

                // Save the workbook
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Calculates a print area string that includes only visible rows and columns
        /// within the used range of the worksheet.
        /// </summary>
        /// <param name="worksheet">The worksheet to evaluate.</param>
        /// <returns>A range string like "A1:C8" or null/empty if no visible cells exist.</returns>
        private static string GetVisiblePrintArea(Worksheet worksheet)
        {
            // Determine the used range limits
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxCol = worksheet.Cells.MaxDataColumn;

            if (maxRow < 0 || maxCol < 0)
                return null; // No data at all

            int firstVisibleRow = -1;
            int lastVisibleRow = -1;
            int firstVisibleCol = -1;
            int lastVisibleCol = -1;

            // Find first and last visible rows
            for (int row = 0; row <= maxRow; row++)
            {
                if (!worksheet.Cells.Rows[row].IsHidden)
                {
                    if (firstVisibleRow == -1) firstVisibleRow = row;
                    lastVisibleRow = row;
                }
            }

            // Find first and last visible columns
            for (int col = 0; col <= maxCol; col++)
            {
                if (!worksheet.Cells.Columns[col].IsHidden)
                {
                    if (firstVisibleCol == -1) firstVisibleCol = col;
                    lastVisibleCol = col;
                }
            }

            // If no visible rows or columns were found, return null
            if (firstVisibleRow == -1 || firstVisibleCol == -1)
                return null;

            // Convert zero‑based indices to Excel A1 style
            string startCell = $"{CellsHelper.ColumnIndexToName(firstVisibleCol)}{firstVisibleRow + 1}";
            string endCell   = $"{CellsHelper.ColumnIndexToName(lastVisibleCol)}{lastVisibleRow + 1}";

            return $"{startCell}:{endCell}";
        }
    }
}