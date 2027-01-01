// Title: Set column chart gap width to 150% for tighter spacing using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column chart gap width to 150 percent | How to reduce spacing between columns in an Excel chart with Aspose.Cells | Adjust bar chart column gap using Chart.GapWidth in C# | Example of changing column chart gap width in Aspose.Cells for .NET | Tighten column spacing in Excel chart programmatically with Aspose.Cells
// Tags: Aspose.Cells Chart.GapWidth property | C# column chart spacing adjustment | Excel column chart gap width setting | Aspose.Cells column chart formatting | tight column spacing Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Creates a workbook, adds sample data, inserts a column chart, sets its GapWidth to 150 (150% of a column width) to make columns tighter, and saves the file as AdjustedGapWidthChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series1");
            sheet.Cells["C1"].PutValue("Series2");

            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            sheet.Cells["C2"].PutValue(15);
            sheet.Cells["C3"].PutValue(25);
            sheet.Cells["C4"].PutValue(35);

            // Add a column (bar) chart to the worksheet
            // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart (including categories and series)
            // The range includes the header row so that series names are taken from B1:C1
            chart.SetChartDataRange("A1:C4", true);

            // Adjust the gap width to 150 percent for tighter column spacing
            // Valid values are 0‑500; 150 means the gap is 150% of a single column width
            chart.GapWidth = 150;

            // Optional: give the chart a title
            chart.Title.Text = "Sample Column Chart with GapWidth = 150%";

            // Save the workbook to a file
            string outputPath = "AdjustedGapWidthChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
