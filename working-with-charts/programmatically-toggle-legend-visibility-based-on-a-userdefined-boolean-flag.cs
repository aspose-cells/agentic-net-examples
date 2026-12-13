// Title: C# console program that toggles Excel chart legend visibility with Aspose.Cells using a command‑line flag
// Common Searches: aspnet hide chart legend Aspose.Cells command line argument | c# Aspose.Cells set Legend.IsDeleted based on user input | how to programmatically show or hide a chart legend in an Excel file using Aspose.Cells | toggle Excel chart legend visibility from a console application with Aspose.Cells | Aspose.Cells C# example for controlling chart legend visibility
// Tags: Aspose.Cells legend control API | Legend.IsDeleted property example | command‑line driven chart formatting | column chart with configurable legend | save workbook after modifying chart legend

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendToggleDemo
{
    // A C# console example that reads a 'show' or 'hide' flag from the command line, loads an existing workbook or creates a new one with sample data, adds a column chart if none exists, and sets the chart's Legend.IsDeleted property to display or hide the legend before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the desired legend visibility.
            // Default is to show the legend.
            bool showLegend = true;
            string inputPath = null;
            string outputPath = "Result.xlsx";

            if (args.Length > 0)
            {
                string flag = args[0].Trim().ToLowerInvariant();
                if (flag == "hide")
                    showLegend = false;
                else if (flag == "show")
                    showLegend = true;
                else
                    Console.WriteLine("Unrecognized flag '{0}'. Expected 'show' or 'hide'. Defaulting to show.", args[0]);
            }

            if (args.Length > 1)
                inputPath = args[1];

            if (args.Length > 2)
                outputPath = args[2];

            try
            {
                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath))
                {
                    // Load existing workbook.
                    Console.WriteLine("Loading workbook from: " + inputPath);
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with sample data.
                    Console.WriteLine("Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample data
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Value");
                    cells["A2"].PutValue("A");
                    cells["A3"].PutValue("B");
                    cells["A4"].PutValue("C");
                    cells["B2"].PutValue(10);
                    cells["B3"].PutValue(20);
                    cells["B4"].PutValue(30);
                }

                // Ensure there is at least one worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a chart if none exists.
                Chart chart;
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("Adding a new column chart.");
                    int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    chart = worksheet.Charts[chartIndex];
                    // Set data range for the chart.
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                }
                else
                {
                    chart = worksheet.Charts[0];
                }

                // Toggle legend visibility.
                Legend legend = chart.Legend;
                // The Legend.IsDeleted property controls visibility.
                legend.IsDeleted = !showLegend;
                Console.WriteLine("Legend visibility set to: {0}", showLegend ? "Shown" : "Hidden");

                // Save the workbook.
                Console.WriteLine("Saving workbook to: " + outputPath);
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
