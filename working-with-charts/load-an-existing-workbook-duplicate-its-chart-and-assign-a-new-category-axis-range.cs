using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DuplicateChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first sheet

                // Ensure there is at least one chart to duplicate
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any charts to duplicate.");
                    return;
                }

                // Get the first chart (source chart)
                Chart srcChart = worksheet.Charts[0];

                // Create a new chart with the same type.
                // Position is set to a default area (you can adjust as needed).
                int newChartIndex = worksheet.Charts.Add(
                    srcChart.Type,
                    5,   // upper left row
                    0,   // upper left column
                    20,  // lower right row
                    8);  // lower right column

                Chart newChart = worksheet.Charts[newChartIndex];

                // -----------------------------------------------------------------
                // Copy series from the source chart to the new chart
                // -----------------------------------------------------------------
                foreach (Series srcSeries in srcChart.NSeries)
                {
                    // Add a new series to the destination chart using the same data range.
                    // The second argument (isVertical) is set to true – adjust if your data is horizontal.
                    newChart.NSeries.Add(srcSeries.Values, true);

                    // Retrieve the series we just added (it will be the last one in the collection)
                    Series destSeries = newChart.NSeries[newChart.NSeries.Count - 1];

                    // Copy common series properties
                    destSeries.Name = srcSeries.Name;
                    destSeries.Type = srcSeries.Type;
                    destSeries.Marker.MarkerStyle = srcSeries.Marker.MarkerStyle;
                    destSeries.Marker.ForegroundColor = srcSeries.Marker.ForegroundColor;
                    destSeries.Marker.BackgroundColor = srcSeries.Marker.BackgroundColor;
                }

                // -----------------------------------------------------------------
                // Copy category axis data (if any) and then assign a new range
                // -----------------------------------------------------------------
                // Preserve the original category data
                newChart.NSeries.CategoryData = srcChart.NSeries.CategoryData;

                // Assign a new category axis range – change this to whatever you need
                // Example: using cells D2:D5 as the new categories
                newChart.NSeries.CategoryData = "D2:D5";

                // If the original chart used a secondary category axis, copy that as well
                if (!string.IsNullOrEmpty(srcChart.NSeries.SecondCategoryData))
                {
                    newChart.NSeries.SecondCategoryData = srcChart.NSeries.SecondCategoryData;
                }

                // -----------------------------------------------------------------
                // Save the workbook with the duplicated chart
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}