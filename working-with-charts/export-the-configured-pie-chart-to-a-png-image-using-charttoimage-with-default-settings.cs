// Title: Export a Pie Chart to PNG using Aspose.Cells Chart.ToImage with default options in C#
// Common Searches: C# Aspose.Cells export pie chart as PNG using Chart.ToImage | How to save an Excel pie chart to a PNG image with default settings in .NET | Aspose.Cells Chart.ToImage example for PNG output in a console app | Generate PNG from a pie chart created in an Aspose.Cells workbook | Default ImageOrPrintOptions for exporting charts to PNG in C#
// Tags: Aspose.Cells chart to PNG conversion | Chart.ToImage default image options | C# export Excel chart as image | pie chart image rendering Aspose.Cells | console application chart PNG export

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportPieChartToPng
{
    // The sample creates a workbook, fills cells A1:B6 with category and value data, adds a pie chart, assigns the data series and categories, sets a title and slice angle, configures ImageOrPrintOptions for PNG with default settings, and calls Chart.ToImage to write the chart to "PieChart.png". The workbook is also saved as "WorkbookWithPieChart.xlsx" for reference.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the pie chart
            // Column A – Categories, Column B – Values
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(30);
            sheet.Cells["A3"].PutValue("Bananas");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("Cherries");
            sheet.Cells["B4"].PutValue(25);
            sheet.Cells["A5"].PutValue("Dates");
            sheet.Cells["B5"].PutValue(15);
            sheet.Cells["A6"].PutValue("Elderberries");
            sheet.Cells["B6"].PutValue(10);

            // Add a pie chart to the worksheet
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 8);
            Chart pieChart = sheet.Charts[chartIndex];

            // Set the data range for the chart (values) and the category labels
            pieChart.NSeries.Add("B2:B6", true);
            pieChart.NSeries.CategoryData = "A2:A6";

            // Optional: set a title and first slice angle
            pieChart.Title.Text = "Fruit Distribution";
            pieChart.FirstSliceAngle = 0; // start at the top

            // Use default image options (PNG) to export the chart
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png
                // No need to set resolution or quality for default export
            };

            // Export the chart to a PNG file
            string outputPath = "PieChart.png";
            try
            {
                pieChart.ToImage(outputPath, imgOptions);
                Console.WriteLine($"Pie chart successfully exported to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error exporting chart: {ex.Message}");
            }

            // Optionally, save the workbook for reference
            workbook.Save("WorkbookWithPieChart.xlsx");
        }
    }
}
