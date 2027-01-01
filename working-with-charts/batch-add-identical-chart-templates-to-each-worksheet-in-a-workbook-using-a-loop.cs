// Title: How to batch add the same column chart template to every worksheet in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add identical column chart to all worksheets in a workbook | loop through worksheets and insert a chart template with Aspose.Cells .NET | batch create column charts on each sheet of an existing Excel file using Aspose.Cells | automate chart template insertion for multiple worksheets in Aspose.Cells C# | populate sample data and add chart to every worksheet programmatically with Aspose.Cells
// Tags: add column chart to each worksheet Aspose.Cells | worksheet iteration for chart creation C# | sample data injection for chart Aspose.Cells | save Excel workbook with charts Aspose.Cells | automated chart template deployment .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartBatchAdd
{
    // The example loads an existing workbook (or creates a new one), loops through all worksheets, ensures sample data exists, adds a column chart (A1:B5) with a title and legend to each sheet, and saves the workbook with the new charts using Aspose.Cells for .NET.
    class Program
    {
        /// <param name="worksheet">The worksheet to which the chart will be added.</param>
        private static void AddChartTemplate(Worksheet worksheet)
        {
            try
            {
                // Ensure the worksheet has some data; if not, populate sample data.
                Cells cells = worksheet.Cells;
                if (cells["A1"].Value == null && cells["B5"].Value == null)
                {
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Value");
                    cells["A2"].PutValue("Item 1");
                    cells["B2"].PutValue(10);
                    cells["A3"].PutValue("Item 2");
                    cells["B3"].PutValue(20);
                    cells["A4"].PutValue("Item 3");
                    cells["B4"].PutValue(30);
                    cells["A5"].PutValue("Item 4");
                    cells["B5"].PutValue(40);
                }

                // Add a Column chart (rows 5‑15, columns 0‑5).
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart (including headers).
                chart.NSeries.Add("A1:B5", true);

                // Optional appearance customisation.
                chart.Title.Text = "Sample Column Chart";
                chart.ShowLegend = true;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to add chart to worksheet \"{worksheet.Name}\": {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            // Resolve input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_with_charts.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if the file exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook(); // starts with a single default worksheet
                }

                // Add the chart template to every worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    AddChartTemplate(sheet);
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Successfully added chart templates to all worksheets.");
                Console.WriteLine($"Input file : {inputPath}");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
