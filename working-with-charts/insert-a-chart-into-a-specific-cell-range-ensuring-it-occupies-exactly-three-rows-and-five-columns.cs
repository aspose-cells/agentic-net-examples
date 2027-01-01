// Title: How to insert a column chart into a three‑row by five‑column range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# place a column chart in a specific cell range | set chart size to exactly 3 rows and 5 columns with Aspose.Cells | move Aspose.Cells chart to cells D2 through H4 | define chart anchor coordinates in a workbook using Aspose.Cells | add column chart with data source A2:B4 and fixed area in C#
// Tags: Aspose.Cells chart placement range | C# column chart cell anchoring | Aspose.Cells chart.Move exact cells | chart area definition startRow endRow Aspose.Cells | Aspose.Cells set NSeries data source range

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartInsert
{
    // The example creates a new workbook, adds sample data, calculates a start cell (D2) and an end cell to cover three rows and five columns, inserts a column chart in that exact range, assigns the data series and category ranges, reinforces the position with the chart.Move method, prints the chart's anchor coordinates, and saves the workbook as ChartInRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data for the chart
                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(25);

                // Define the range where the chart will be placed.
                // We want the chart to occupy exactly 3 rows and 5 columns.
                // Choose a starting cell, e.g., D2 (row index 1, column index 3).
                int startRow = 1;      // zero‑based index for row 2 (D2)
                int startColumn = 3;   // zero‑based index for column D

                int endRow = startRow + 2;      // 3 rows total (1,2,3)
                int endColumn = startColumn + 4; // 5 columns total (3,4,5,6,7)

                // Add a chart of type Column
                int chartIndex = sheet.Charts.Add(ChartType.Column, startRow, startColumn, endRow, endColumn);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Use the data we placed in A1:B4
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Optional: give the chart a title
                chart.Title.Text = "Sample Column Chart";

                // Ensure the chart occupies exactly the defined cell range
                // The Add method already positions it, but we reinforce it with Move
                chart.Move(startRow, startColumn, endRow, endColumn);

                // Verify placement by outputting the chart's anchor coordinates
                Console.WriteLine("Chart placed at:");
                Console.WriteLine($"  UpperLeftRow    = {chart.ChartObject.UpperLeftRow}");
                Console.WriteLine($"  UpperLeftColumn = {chart.ChartObject.UpperLeftColumn}");
                Console.WriteLine($"  LowerRightRow   = {chart.ChartObject.LowerRightRow}");
                Console.WriteLine($"  LowerRightColumn= {chart.ChartObject.LowerRightColumn}");

                // Save the workbook
                string outputPath = "ChartInRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
