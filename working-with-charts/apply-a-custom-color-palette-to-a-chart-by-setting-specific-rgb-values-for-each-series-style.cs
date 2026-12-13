// Title: How to assign a custom RGB color palette to each series of a column chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set individual series colors in a column chart with RGB values | Apply solid fill colors to chart series programmatically with Aspose.Cells .NET | Change border and fill color of each column series in an Aspose.Cells workbook | Create a custom color palette for chart series using Aspose.Cells API in C# | Set series fill format to solid and specify RGB colors in Aspose.Cells chart
// Tags: set series solid fill color Aspose.Cells C# | column chart series RGB color Aspose.Cells | chart series border styling Aspose.Cells | apply solid fill format to chart series .NET | set series fill type Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for FillType enum

// The example creates a workbook, adds month labels and three data series, inserts a column chart, defines an RGB color array (red, green, blue), and iterates through each chart series to set a solid fill color from the palette and a black border, then saves the file as CustomPaletteChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data
            cells["A1"].PutValue("Month");
            cells["B1"].PutValue("Series 1");
            cells["C1"].PutValue("Series 2");
            cells["D1"].PutValue("Series 3");

            string[] months = { "Jan", "Feb", "Mar", "Apr" };
            double[,] data = {
                { 10, 20, 30 },
                { 15, 25, 35 },
                { 20, 30, 40 },
                { 25, 35, 45 }
            };

            for (int i = 0; i < months.Length; i++)
            {
                cells[i + 2, 0].PutValue(months[i]); // Column A
                for (int j = 0; j < 3; j++)
                {
                    cells[i + 2, j + 1].PutValue(data[i, j]); // Columns B-D
                }
            }

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Add three series (one for each data column)
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries[0].Name = "Series 1";

            chart.NSeries.Add("C2:C5", true);
            chart.NSeries[1].Name = "Series 2";

            chart.NSeries.Add("D2:D5", true);
            chart.NSeries[2].Name = "Series 3";

            // Set category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A5";

            // Define a custom color palette (RGB values)
            Color[] customPalette = new Color[]
            {
                Color.FromArgb(255, 0, 0),   // Red
                Color.FromArgb(0, 128, 0),   // Green
                Color.FromArgb(0, 0, 255)    // Blue
            };

            // Apply the custom colors to each series
            for (int i = 0; i < chart.NSeries.Count; i++)
            {
                Series series = chart.NSeries[i];

                // Set solid fill color for the series columns
                series.Area.FillFormat.FillType = FillType.Solid;
                series.Area.FillFormat.SolidFill.Color = customPalette[i];

                // Optional: set a black border for better visual separation
                series.Border.Color = Color.Black;
            }

            // Save the workbook
            string outputFile = "CustomPaletteChart.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
