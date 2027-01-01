using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for chart related enums and classes

namespace WorkbookChartAppender
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output directories relative to the executable location
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string inputDir = Path.Combine(baseDir, "InputWorkbooks");
            string outputDir = Path.Combine(baseDir, "OutputWorkbooks");

            // Ensure the output directory exists
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Verify that the input directory exists
            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory not found: {inputDir}");
                Console.WriteLine("Create the directory and place .xlsx files to process.");
                return;
            }

            // Get all .xlsx files in the input directory
            string[] workbookFiles = Directory.GetFiles(inputDir, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputDir}");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Length} workbook(s) to process.");

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    // Verify the file still exists before loading
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found (skipped): {filePath}");
                        continue;
                    }

                    Console.WriteLine($"\nProcessing workbook: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Use the first worksheet (or create one if none exist)
                    Worksheet worksheet;
                    if (workbook.Worksheets.Count > 0)
                    {
                        worksheet = workbook.Worksheets[0];
                    }
                    else
                    {
                        int newIndex = workbook.Worksheets.Add();
                        worksheet = workbook.Worksheets[newIndex];
                    }

                    // Ensure there is sample data for the chart; populate if empty
                    if (worksheet.Cells.MaxDataRow < 1)
                    {
                        PopulateSampleData(worksheet);
                    }

                    // Add a column chart to the worksheet (rows 5‑20, columns 0‑10)
                    int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = worksheet.Charts[chartIndex];

                    // Configure chart title
                    chart.Title.Text = "Sales Overview";

                    // Define data ranges (values in B2:B5, categories in A2:A5)
                    string valueRange = "B2:B5";
                    string categoryRange = "A2:A5";

                    // Add series and set category data
                    chart.NSeries.Add(valueRange, true);
                    chart.NSeries.CategoryData = categoryRange;

                    // Optional visual settings
                    chart.ShowLegend = true;
                    chart.Legend.Position = LegendPositionType.Bottom;

                    // Save the modified workbook to the output directory
                    string outputPath = Path.Combine(outputDir, Path.GetFileName(filePath));
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook saved with chart: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("\nProcessing completed.");
        }

        /// <summary>
        /// Populates the worksheet with a simple sample data table used by the chart.
        /// </summary>
        /// <param name="ws">Worksheet to populate.</param>
        private static void PopulateSampleData(Worksheet ws)
        {
            // Header row
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");

            // Sample rows
            ws.Cells["A2"].PutValue("Q1");
            ws.Cells["B2"].PutValue(120);

            ws.Cells["A3"].PutValue("Q2");
            ws.Cells["B3"].PutValue(150);

            ws.Cells["A4"].PutValue("Q3");
            ws.Cells["B4"].PutValue(170);

            ws.Cells["A5"].PutValue("Q4");
            ws.Cells["B5"].PutValue(200);
        }
    }
}