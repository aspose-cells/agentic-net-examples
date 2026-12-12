// Title: Set chart legend font to 12 pt Arial in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change chart legend font size to 12 points | How to set legend font name to Arial in an Excel chart with Aspose.Cells | C# code to update Excel chart legend font using Aspose.Cells library | Apply custom font to chart legend in Aspose.Cells .NET | Modify legend appearance of Excel chart programmatically with Aspose.Cells
// Tags: chart legend font formatting Aspose.Cells | set legend font size Excel .NET | apply Arial font to chart legend C# | modify chart legend appearance Aspose.Cells | Excel chart styling with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendFontUpdater
{
    // The sample loads an Excel workbook (creating a sample column chart if none exist), iterates through each chart on the first worksheet, and sets the legend's font to 12‑point Arial via the Chart.Legend.Font properties, then saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise use default file names.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one chart in the worksheet.
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the first worksheet. Creating a sample chart...");

                    // Populate sample data.
                    worksheet.Cells["A1"].PutValue("Category");
                    worksheet.Cells["B1"].PutValue("Value");
                    worksheet.Cells["A2"].PutValue("A");
                    worksheet.Cells["A3"].PutValue("B");
                    worksheet.Cells["A4"].PutValue("C");
                    worksheet.Cells["B2"].PutValue(10);
                    worksheet.Cells["B3"].PutValue(20);
                    worksheet.Cells["B4"].PutValue(30);

                    // Add a column chart.
                    int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = worksheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                    chart.Title.Text = "Sample Chart";

                    // Apply legend font settings to the newly created chart.
                    ApplyLegendFontSettings(chart);
                }
                else
                {
                    // Apply the font changes to each chart in the worksheet.
                    foreach (Chart chart in worksheet.Charts)
                    {
                        ApplyLegendFontSettings(chart);
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occurred during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="chart">The chart whose legend will be formatted.</param>
        private static void ApplyLegendFontSettings(Chart chart)
        {
            if (chart == null)
                throw new ArgumentNullException(nameof(chart));

            // Set legend font to 12pt Arial.
            chart.Legend.Font.Size = 12;
            chart.Legend.Font.Name = "Arial";

            Console.WriteLine($"Updated legend font for chart '{chart.Name ?? "<unnamed>"}' to 12pt Arial.");
        }
    }
}
