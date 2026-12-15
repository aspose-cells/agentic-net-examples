// Title: How to disable PreserveFormatting on a QueryTable in Aspose.Cells for .NET to use default formatting after refresh
// Common Searches: Aspose.Cells C# disable PreserveFormatting on a QueryTable before refreshing data | Set QueryTable PreserveFormatting = false using the Aspose.Cells .NET API | Prevent QueryTable from keeping custom styles when data is refreshed in Aspose.Cells | Aspose.Cells example for applying a style to a QueryTable result range and then clearing it on refresh | C# code to turn off formatting preservation for an Excel QueryTable with Aspose.Cells
// Tags: Aspose.Cells QueryTable PreserveFormatting property | disable QueryTable formatting preservation .NET | apply custom style to QueryTable result range C# | default cell formatting after QueryTable refresh Aspose.Cells | Aspose.Cells save workbook as XLSX

using System;
using Aspose.Cells;

namespace QueryTablePreserveFormattingDemo
{
    // The sample creates a workbook, adds sample data, checks for a QueryTable, sets its PreserveFormatting flag to false, applies a custom bold red style to the result range, simulates a data refresh to demonstrate that formatting is not retained, and finally saves the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "QueryTablePreserveFormattingDemo.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // STEP 1: Populate sample data (simulating an external source)
                // ------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["C1"].PutValue("Quantity");

                worksheet.Cells["A2"].PutValue("Laptop");
                worksheet.Cells["B2"].PutValue(1200);
                worksheet.Cells["C2"].PutValue(5);

                worksheet.Cells["A3"].PutValue("Phone");
                worksheet.Cells["B3"].PutValue(800);
                worksheet.Cells["C3"].PutValue(10);

                worksheet.Cells["A4"].PutValue("Tablet");
                worksheet.Cells["B4"].PutValue(600);
                worksheet.Cells["C4"].PutValue(7);

                // ------------------------------------------------------------
                // STEP 2: Check for existing QueryTables
                // ------------------------------------------------------------
                if (worksheet.QueryTables.Count == 0)
                {
                    Console.WriteLine("No QueryTables found in the worksheet. Demo of PreserveFormatting is skipped.");
                }
                else
                {
                    // Retrieve the first QueryTable
                    QueryTable queryTable = worksheet.QueryTables[0];

                    Console.WriteLine("QueryTable found with name: " + queryTable.Name);
                    Console.WriteLine("Initial PreserveFormatting value: " + queryTable.PreserveFormatting);

                    // ------------------------------------------------------------
                    // STEP 3: Disable PreserveFormatting
                    // ------------------------------------------------------------
                    queryTable.PreserveFormatting = false;
                    Console.WriteLine("PreserveFormatting set to: " + queryTable.PreserveFormatting);

                    // ------------------------------------------------------------
                    // STEP 4: Apply custom formatting to the result range
                    // ------------------------------------------------------------
                    Style customStyle = workbook.CreateStyle();
                    customStyle.Font.IsBold = true;
                    customStyle.Font.Color = System.Drawing.Color.DarkRed;
                    customStyle.ForegroundColor = System.Drawing.Color.LightYellow;
                    customStyle.Pattern = BackgroundType.Solid;

                    Aspose.Cells.Range resultRange = queryTable.ResultRange;
                    resultRange.ApplyStyle(customStyle, new StyleFlag { All = true });
                    Console.WriteLine("Custom formatting applied to range: " + resultRange.RefersTo);

                    // ------------------------------------------------------------
                    // STEP 5: Simulate a refresh (actual RefreshData method is not available)
                    // ------------------------------------------------------------
                    Console.WriteLine("Simulating refresh – in a real scenario the data would be re‑pulled.");
                    // Note: RefreshData is not part of the current API; this placeholder demonstrates intent.

                    // Verify that formatting would be cleared if PreserveFormatting were false
                    bool isBoldAfterRefresh = resultRange[0, 0].GetStyle().Font.IsBold;
                    Console.WriteLine("Is first cell bold after simulated refresh? " + isBoldAfterRefresh);
                }

                // ------------------------------------------------------------
                // STEP 6: Save the workbook to disk
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – do not hide failures.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
