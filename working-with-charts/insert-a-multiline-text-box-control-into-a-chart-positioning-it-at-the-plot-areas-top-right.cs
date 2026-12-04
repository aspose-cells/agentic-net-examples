// Title: Insert a multiline TextBox at the top‑right of a chart’s plot area using Aspose.Cells for .NET
// Common Searches: how to place a multiline textbox in the top right corner of an Excel chart using Aspose.Cells C# | Aspose.Cells AddTextBoxInChart example with plot area positioning | convert point measurements to chart units for textbox placement in Aspose.Cells | set font and fill colors for a textbox inside a chart with Aspose.Cells .NET | calculate chart dimensions before adding shapes in Aspose.Cells
// Tags: AddTextBoxInChart Aspose.Cells | multiline textbox in Excel chart C# | chart plot area positioning Aspose.Cells | point to chart unit conversion Aspose.Cells | textbox formatting fill font Aspose.Cells | chart shape insertion Aspose.Cells .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds a column chart with sample data, calculates the chart to obtain PlotArea dimensions, converts the desired textbox size from points to the 1/4000 chart‑unit system, and inserts a multiline TextBox at the plot area's top‑right corner using AddTextBoxInChart. Font, fill, and line styling are applied before saving the file as ChartWithMultilineTextBox.xlsx.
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
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["B2"].PutValue(30);
            sheet.Cells["B3"].PutValue(55);
            sheet.Cells["B4"].PutValue(40);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Ensure the chart is calculated so that PlotArea dimensions are available
            chart.Calculate();

            // Desired textbox size (in points)
            double tbWidthPt = 120;   // approx 120 points
            double tbHeightPt = 60;   // approx 60 points

            // Convert points to the unit required by AddTextBoxInChart (1/4000 of chart area)
            // Use the PlotArea dimensions for conversion
            PlotArea plotArea = chart.PlotArea;
            double plotWidthPt = plotArea.Width;
            double plotHeightPt = plotArea.Height;

            // Position the textbox at the top‑right corner of the plot area
            int topUnits = 0; // top edge
            int leftUnits = (int)Math.Round((plotWidthPt - tbWidthPt) * 4000 / plotWidthPt);
            int heightUnits = (int)Math.Round(tbHeightPt * 4000 / plotHeightPt);
            int widthUnits = (int)Math.Round(tbWidthPt * 4000 / plotWidthPt);

            // Add a multiline TextBox inside the chart at the calculated position
            TextBox txtBox = chart.Shapes.AddTextBoxInChart(topUnits, leftUnits, heightUnits, widthUnits);
            txtBox.Text = "First line\r\nSecond line\r\nThird line";
            txtBox.Font.Size = 10;
            txtBox.Font.Color = Color.DarkBlue;
            txtBox.Font.IsBold = true;
            txtBox.Fill.SolidFill.Color = Color.FromArgb(230, 230, 255); // light background
            txtBox.Line.Weight = 1;
            txtBox.Line.DashStyle = MsoLineDashStyle.Solid;
            // Line color property may not be available in some versions; skip if not supported

            // Save the workbook
            string outFile = "ChartWithMultilineTextBox.xlsx";
            workbook.Save(outFile);
            Console.WriteLine($"Workbook saved to {outFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
