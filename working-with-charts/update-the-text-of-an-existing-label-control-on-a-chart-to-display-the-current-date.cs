// Title: Add or update a chart label with the current date using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart label text to today's date | How to insert a dynamic date label into an Excel chart with Aspose.Cells | Update existing chart annotation to show report date in .NET | Change label content in a column chart programmatically using Aspose.Cells | Add label inside chart area and format date in C# Aspose.Cells
// Tags: chart label text update Aspose.Cells | add label in chart Aspose.Cells C# | set label date format Excel chart Aspose.Cells | column chart annotation dynamic date .NET | Shapes.AddLabelInChart example C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace UpdateChartLabel
{
    // The example creates a workbook, adds a column chart with sample data, inserts a label into the chart area, sets the label text to the current date (yyyy-MM-dd) with custom font styling, and saves the file as ChartWithDateLabel.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data for the chart
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Fruits");
                worksheet.Cells["A3"].PutValue("Vegetables");
                worksheet.Cells["A4"].PutValue("Grains");

                worksheet.Cells["B1"].PutValue("Sales");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(80);
                worksheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet
                // -----------------------------------------------------------------
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Product Sales";

                // -----------------------------------------------------------------
                // 4. Add a label to the chart (if it does not already exist)
                // -----------------------------------------------------------------
                // The coordinates are expressed in 1/4000 of the chart area.
                // Here we place the label near the top‑left corner.
                Label label = chart.Shapes.AddLabelInChart(
                    top: 200,   // vertical offset
                    left: 200,  // horizontal offset
                    height: 400, // height of the label
                    width: 2000 // width of the label
                );

                // -----------------------------------------------------------------
                // 5. Update the label text to the current date
                // -----------------------------------------------------------------
                string currentDate = DateTime.Now.ToString("yyyy-MM-dd");
                label.Text = $"Report Date: {currentDate}";
                label.Font.Size = 12;
                label.Font.Color = System.Drawing.Color.Blue;

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "ChartWithDateLabel.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Label text set to: {label.Text}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
