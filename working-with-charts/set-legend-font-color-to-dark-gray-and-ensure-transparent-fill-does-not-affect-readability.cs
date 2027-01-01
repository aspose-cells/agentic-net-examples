// Title: How to set a chart legend’s font color to dark gray and make its background transparent with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set chart legend font color to dark gray | Make chart legend background transparent using Aspose.Cells .NET | Change legend entry text fill and color in an Aspose.Cells column chart | Render Aspose.Cells chart to PNG with transparent background and custom legend style | C# code to customize legend appearance in Aspose.Cells chart
// Tags: legend font color customization Aspose.Cells | transparent legend background Aspose.Cells | chart legend entry styling C# | Aspose.Cells chart rendering PNG transparent | column chart legend appearance Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace LegendCustomizationDemo
{
    // The example creates a workbook, adds a column chart, sets the legend background mode to transparent, changes the legend font color to dark gray, ensures each legend entry’s text fill is enabled with the same color, saves the workbook as XLSX, and renders the chart to a PNG image with a transparent background.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["A5"].PutValue("Q4");
            sheet.Cells["B5"].PutValue(200);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // ------------------------------
            // Legend customization
            // ------------------------------

            // Access the legend object
            Legend legend = chart.Legend;

            // Ensure the legend background is transparent so it does not obscure the chart
            legend.BackgroundMode = BackgroundMode.Transparent;

            // Set the legend font color to dark gray for good contrast on any background
            // DarkGray is a predefined System.Drawing.Color; alternatively use custom RGB.
            legend.Font.Color = Color.DarkGray;

            // Optional: make sure the legend text itself does not have a fill that could hide the color
            // This is relevant when the legend entries are accessed directly.
            foreach (LegendEntry entry in chart.Legend.LegendEntries)
            {
                // Ensure text fill is enabled (no transparent fill on text)
                entry.IsTextNoFill = false;
                // Apply the same dark gray color to each entry's font
                entry.Font.Color = Color.DarkGray;
            }

            // ------------------------------
            // Save the workbook
            // ------------------------------
            string workbookPath = "LegendCustomization.xlsx";
            workbook.Save(workbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {workbookPath}");

            // ------------------------------
            // Render the chart as a PNG with a transparent background
            // ------------------------------
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                Transparent = true,               // Make the image background transparent
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // Render the chart to an image file
            string chartImagePath = "LegendCustomizationChart.png";
            chart.ToImage(chartImagePath, imgOptions);
            Console.WriteLine($"Chart image saved to {chartImagePath}");

            // End of demo
        }
    }
}
