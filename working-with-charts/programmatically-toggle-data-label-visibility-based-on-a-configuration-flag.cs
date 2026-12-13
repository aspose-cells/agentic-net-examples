// Title: Programmatically toggle Excel chart data label visibility with Aspose.Cells for .NET based on a command‑line flag
// Common Searches: C# Aspose.Cells hide chart data labels conditionally | set ShowValue for DataLabels in Aspose.Cells chart using a boolean argument | how to control data label visibility in a column chart with Aspose.Cells .NET | toggle Excel chart series labels from command line with Aspose.Cells | Aspose.Cells chart DataLabels ShowCategoryName ShowSeriesName example
// Tags: Aspose.Cells chart DataLabels visibility control | C# toggle Excel chart data labels | conditional DataLabels ShowValue Aspose.Cells | column chart series label settings Aspose.Cells | save workbook after chart label modification Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace DataLabelToggleDemo
{
    // The sample creates a workbook, adds a column chart, accesses the first series' DataLabels, and sets ShowValue, ShowCategoryName, and ShowSeriesName according to a command‑line boolean flag, then saves the file as DataLabelToggleResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the flag from command‑line arguments or default to false.
            bool showDataLabels = false;
            if (args.Length > 0)
            {
                bool parsed;
                if (bool.TryParse(args[0], out parsed))
                {
                    showDataLabels = parsed;
                }
                else
                {
                    Console.WriteLine("Invalid argument. Expected 'true' or 'false'. Using default: false.");
                }
            }

            Console.WriteLine($"Data labels will be {(showDataLabels ? "shown" : "hidden")}.");

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Sample rows
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // -----------------------------------------------------------------
                // 2. Add a column chart that uses the sample data.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series.
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";     // Categories

                // -----------------------------------------------------------------
                // 3. Access the DataLabels of the first series and toggle visibility.
                // -----------------------------------------------------------------
                Series firstSeries = chart.NSeries[0];
                DataLabels dataLabels = firstSeries.DataLabels;

                // Show or hide the value label according to the flag.
                dataLabels.ShowValue = showDataLabels;

                // Optionally, also control other label parts (category name, series name).
                dataLabels.ShowCategoryName = showDataLabels;
                dataLabels.ShowSeriesName = showDataLabels;

                // If you want to completely hide the label objects, you can also set IsDeleted.
                // dataLabels.IsDeleted = !showDataLabels; // Uncomment if full removal is required.

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "DataLabelToggleResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
