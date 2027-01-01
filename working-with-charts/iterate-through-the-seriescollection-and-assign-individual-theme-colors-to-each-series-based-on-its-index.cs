using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for FillPattern enum

namespace SeriesColorAssignmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Jan");
                worksheet.Cells["A3"].PutValue("Feb");
                worksheet.Cells["A4"].PutValue("Mar");
                worksheet.Cells["A5"].PutValue("Apr");

                worksheet.Cells["B1"].PutValue("Series 1");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["B4"].PutValue(30);
                worksheet.Cells["B5"].PutValue(40);

                worksheet.Cells["C1"].PutValue("Series 2");
                worksheet.Cells["C2"].PutValue(15);
                worksheet.Cells["C3"].PutValue(25);
                worksheet.Cells["C4"].PutValue(35);
                worksheet.Cells["C5"].PutValue(45);

                worksheet.Cells["D1"].PutValue("Series 3");
                worksheet.Cells["D2"].PutValue(12);
                worksheet.Cells["D3"].PutValue(22);
                worksheet.Cells["D4"].PutValue(32);
                worksheet.Cells["D5"].PutValue(42);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the series (B1:D5) and indicate that the first column is the category axis
                chart.NSeries.Add("B1:D5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Access the series collection
                SeriesCollection seriesCollection = chart.NSeries;

                // Define a set of theme colors to assign (you can extend this array as needed)
                Color[] themeColors = new Color[]
                {
                    Color.FromArgb(0x5B, 0x9B, 0xD5), // Light Blue
                    Color.FromArgb(0xED, 0x7D, 0x31), // Orange
                    Color.FromArgb(0x70, 0xAD, 0x47), // Green
                    Color.FromArgb(0xC5, 0x49, 0x49), // Red
                    Color.FromArgb(0x9E, 0x5B, 0xC0), // Purple
                    Color.FromArgb(0xFF, 0xC0, 0x00)  // Gold
                };

                // Iterate through each series and assign a color based on its index
                for (int i = 0; i < seriesCollection.Count; i++)
                {
                    Series series = seriesCollection[i];
                    Color chosenColor = themeColors[i % themeColors.Length];

                    // Apply solid fill pattern
                    series.Area.FillFormat.Pattern = FillPattern.Solid;

                    // Set the border color (used for column outlines)
                    series.Border.Color = chosenColor;

                    // Ensure the series has a name for the legend
                    if (string.IsNullOrEmpty(series.Name))
                    {
                        series.Name = $"Series {i + 1}";
                    }

                    Console.WriteLine($"Series {i} assigned color #{chosenColor.ToArgb():X8}");
                }

                // Save the workbook to verify the result
                string outputPath = "SeriesColorAssignmentDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}