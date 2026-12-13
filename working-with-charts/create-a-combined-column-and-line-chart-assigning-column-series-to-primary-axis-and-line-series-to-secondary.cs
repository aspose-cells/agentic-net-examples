// Title: Create a combined column and line chart with primary and secondary axes using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create mixed column and line chart with secondary axis | How to assign a line series to the secondary axis in an Aspose.Cells chart | C# example for combined column and line chart in Excel using Aspose.Cells | Set PlotOnSecondAxis for line series in Aspose.Cells .NET | Generate sales and profit margin chart with column and line series using Aspose.Cells
// Tags: Aspose.Cells combined column line chart | C# mixed chart secondary axis Aspose.Cells | PlotOnSecondAxis property Aspose.Cells | Excel column series primary axis Aspose.Cells | Line series secondary axis Aspose.Cells | Create mixed chart .NET Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace CombinedColumnLineChart
{
    // The sample creates a new workbook, fills it with month, sales, and profit percentage data, adds a mixed column‑line chart, sets the column series to the primary axis and the line series to the secondary axis via the PlotOnSecondAxis property, defines the category axis range, adds a chart title, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Category (e.g., months)
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                // Column B – Column series data (e.g., Sales)
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(210);

                // Column C – Line series data (e.g., Profit Margin %)
                sheet.Cells["C1"].PutValue("Profit %");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(18);
                sheet.Cells["C4"].PutValue(20);
                sheet.Cells["C5"].PutValue(22);

                // Add a combined chart (initially as Column)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the column series (primary axis)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Sales";
                chart.NSeries[0].Type = ChartType.Column; // explicit, though default

                // Add the line series (secondary axis)
                chart.NSeries.Add("C2:C5", true);
                Series lineSeries = chart.NSeries[1];
                lineSeries.Name = "Profit %";
                lineSeries.Type = ChartType.Line;
                lineSeries.PlotOnSecondAxis = true; // assign to secondary axis

                // Set the category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: give the chart a title
                chart.Title.Text = "Sales and Profit Margin";

                // Save the workbook
                string outputPath = "CombinedColumnLineChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart created and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
