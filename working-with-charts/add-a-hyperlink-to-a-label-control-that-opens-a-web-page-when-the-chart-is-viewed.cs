// Title: Create an Excel chart with a clickable label hyperlink using Aspose.Cells for .NET
// Common Searches: how to add a hyperlink to a label inside an Excel chart with Aspose.Cells C# | Aspose.Cells C# set URL on chart shape label | add clickable text label to column chart using Aspose.Cells .NET | assign screen tip and address to chart label in Aspose.Cells workbook | example of chart label hyperlink in Aspose.Cells for .NET
// Tags: chart label hyperlink Aspose.Cells | add label inside chart Aspose.Cells .NET | set hyperlink address on chart shape C# | Excel chart label click action Aspose.Cells | Aspose.Cells chart label formatting C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartLabelHyperlink
{
    // The example creates a workbook, fills it with sample data, adds a column chart, inserts a formatted label inside the chart area, obtains the label's Hyperlink object, sets its URL and screen tip, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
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
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Add a label inside the chart
                // Parameters are (top, left, height, width) in 1/4000 of the chart area
                Label chartLabel = chart.Shapes.AddLabelInChart(2000, 2000, 4000, 8000);
                chartLabel.Text = "Visit Aspose";
                chartLabel.Font.Color = Color.Blue;
                chartLabel.Font.Size = 12;
                chartLabel.Font.IsBold = true;

                // Attach a hyperlink to the label
                // Shape.Hyperlink is read‑only; obtain the Hyperlink object and set its properties
                Hyperlink labelLink = chartLabel.Hyperlink;
                labelLink.Address = "https://www.aspose.com";
                labelLink.ScreenTip = "Open Aspose website";

                // Save the workbook
                string outputPath = "ChartWithLabelHyperlink.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
