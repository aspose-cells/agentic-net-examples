// Title: How to keep cell formatting after refreshing a QueryTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# preserve formatting when refreshing a QueryTable | set PreserveFormatting on QueryTable to retain styles after data refresh | apply custom style to QueryTable result range and keep it after refresh | simulate QueryTable data refresh while preserving cell formatting in Aspose.Cells | check PreserveFormatting property value for QueryTable in a C# workbook
// Tags: querytable preserveformatting c# | apply style to querytable result range aspnet | refresh querytable data without losing formatting aspose.cells | excel workbook querytable formatting preservation | simulate querytable refresh aspose.cells c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace QueryTablePreserveFormattingDemo
{
    // The example loads an Excel workbook, verifies a QueryTable exists, displays its initial PreserveFormatting setting, applies a bold light‑green style to the QueryTable's result range, enables PreserveFormatting, simulates a data refresh by overwriting the range with new values, checks that the formatting remains intact, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "QueryTableSample.xlsx";
            const string outputPath = "QueryTablePreserveFormattingResult.xlsx";

            try
            {
                // Verify that the input file exists before loading.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one QueryTable.
                if (worksheet.QueryTables.Count == 0)
                {
                    Console.WriteLine("No QueryTables were found in the worksheet. The demo cannot continue.");
                    return;
                }

                // Get the first QueryTable.
                QueryTable queryTable = worksheet.QueryTables[0];

                // ------------------------------------------------------------
                // 1. Display the current PreserveFormatting setting.
                // ------------------------------------------------------------
                Console.WriteLine($"Initial PreserveFormatting: {queryTable.PreserveFormatting}");

                // ------------------------------------------------------------
                // 2. Apply a distinct style to the result range of the QueryTable.
                // ------------------------------------------------------------
                Aspose.Cells.Range resultRange = queryTable.ResultRange;
                Style style = workbook.CreateStyle();
                style.Font.IsBold = true;
                style.ForegroundColor = System.Drawing.Color.LightGreen;
                style.Pattern = BackgroundType.Solid;

                foreach (Cell cell in resultRange)
                {
                    cell.SetStyle(style);
                }

                Console.WriteLine($"Applied bold + light‑green background to range {resultRange.RefersTo}.");

                // ------------------------------------------------------------
                // 3. Enable PreserveFormatting so that the style survives a refresh.
                // ------------------------------------------------------------
                queryTable.PreserveFormatting = true;
                Console.WriteLine($"PreserveFormatting set to: {queryTable.PreserveFormatting}");

                // ------------------------------------------------------------
                // 4. Simulate a refresh of the QueryTable.
                // ------------------------------------------------------------
                try
                {
                    // Since QueryTable.RefreshData() is not available, we simulate a refresh
                    // by overwriting the result range with new data.
                    int firstRow = resultRange.FirstRow;
                    int firstColumn = resultRange.FirstColumn;

                    string[,] newData = new string[,]
                    {
                        { "ID", "Product", "Price" },
                        { "1", "Tablet", "350" },
                        { "2", "Headphones", "80" },
                        { "3", "Smartwatch", "200" }
                    };

                    for (int i = 0; i < newData.GetLength(0); i++)
                    {
                        for (int j = 0; j < newData.GetLength(1); j++)
                        {
                            worksheet.Cells[firstRow + i, firstColumn + j].PutValue(newData[i, j]);
                        }
                    }

                    Console.WriteLine("Simulated data refresh completed.");
                }
                catch (Exception refreshEx)
                {
                    Console.WriteLine($"An error occurred during simulated refresh: {refreshEx.Message}");
                }

                // ------------------------------------------------------------
                // 5. Verify that the formatting is still present after the refresh.
                // ------------------------------------------------------------
                bool formattingPreserved = true;
                foreach (Cell cell in resultRange)
                {
                    Style cellStyle = cell.GetStyle();
                    if (!cellStyle.Font.IsBold ||
                        cellStyle.ForegroundColor != System.Drawing.Color.LightGreen)
                    {
                        formattingPreserved = false;
                        break;
                    }
                }

                Console.WriteLine($"Formatting preserved after refresh: {formattingPreserved}");

                // ------------------------------------------------------------
                // 6. Save the workbook to demonstrate the final result.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
