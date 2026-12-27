using System;
using System.IO;
using Aspose.Cells;

class WorksheetComparer
{
    static void Main()
    {
        // Path to the Excel file containing the two worksheets to compare
        string excelPath = @"C:\Data\ComparisonWorkbook.xlsx";

        // Path to the log file where mismatched cell addresses will be written
        string logPath = @"C:\Data\MismatchLog.txt";

        try
        {
            // Verify that the source workbook exists
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file '{excelPath}' was not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(excelPath);

            // Retrieve the two worksheets (by index or name)
            Worksheet sheet1 = workbook.Worksheets[0]; // first worksheet
            Worksheet sheet2 = workbook.Worksheets[1]; // second worksheet

            // Determine the maximum used row and column across both sheets
            int maxRow = Math.Max(sheet1.Cells.MaxDataRow, sheet2.Cells.MaxDataRow);
            int maxCol = Math.Max(sheet1.Cells.MaxDataColumn, sheet2.Cells.MaxDataColumn);

            // Prepare the log file (overwrite if it exists)
            using (StreamWriter logWriter = new StreamWriter(logPath, false))
            {
                // Iterate through each cell within the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        // Retrieve cell values from both sheets
                        object value1 = sheet1.Cells[row, col].Value;
                        object value2 = sheet2.Cells[row, col].Value;

                        // Normalize nulls to empty strings for comparison
                        string str1 = value1?.ToString() ?? string.Empty;
                        string str2 = value2?.ToString() ?? string.Empty;

                        // Compare the string representations (case‑sensitive)
                        if (!str1.Equals(str2))
                        {
                            // Convert column index to Excel column name (A, B, …, AA, AB, …)
                            string columnName = CellsHelper.ColumnIndexToName(col);
                            string cellAddress = $"{columnName}{row + 1}";

                            // Write mismatched address to the log
                            logWriter.WriteLine(cellAddress);
                        }
                    }
                }
            }

            // Optional: inform the user that the process is complete
            Console.WriteLine("Comparison complete. Mismatched cell addresses have been written to:");
            Console.WriteLine(logPath);
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors and display a friendly message
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}