// Title: Resize an Aspose.Cells chart to 500 × 300 points and position it at cell D5 in C#
// Common Searches: Aspose.Cells C# set chart width to 500 points and height to 300 points | How to place an Excel chart at cell D5 using Aspose.Cells .NET | Resize and move chart object in an Aspose.Cells workbook with C# | Set UpperLeftRow and UpperLeftColumn for chart placement in Aspose.Cells | Adjust chart size in points and align it to a specific worksheet cell using Aspose.Cells
// Tags: chartobject width height points Aspose.Cells | upperleftrow upperleftcolumn chart placement C# | resize excel chart Aspose.Cells .NET | align chart to cell D5 Aspose.Cells | chartobject sizing positioning C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartResizeAndPosition
{
    // The example creates a workbook, adds sample data and a column chart, then uses the ChartObject API to set the chart's width to 500 points, height to 300 points, and positions its upper‑left corner at cell D5 by configuring UpperLeftRow and UpperLeftColumn before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Resize the chart to 500 points width and 300 points height
            chart.ChartObject.Width = 500;   // Width in points
            chart.ChartObject.Height = 300; // Height in points

            // Position the chart so its upper‑left corner aligns with cell D5
            // Row and column indices are zero‑based, so D5 corresponds to row 4, column 3
            chart.ChartObject.UpperLeftRow = 4;      // Row index for D5
            chart.ChartObject.UpperLeftColumn = 3;   // Column index for D5

            // Optionally, you can also set offsets within the cell (in points) if finer positioning is needed
            // chart.ChartObject.UpperLeftRowOffset = 0;
            // chart.ChartObject.UpperLeftColumnOffset = 0;

            // Save the workbook to a file
            string outputPath = "ChartResizedAndPositioned.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Chart resized to 500x300 points and positioned at cell D5. Saved to {outputPath}");
        }
    }
}
