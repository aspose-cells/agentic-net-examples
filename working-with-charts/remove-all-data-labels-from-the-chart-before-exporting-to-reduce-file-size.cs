// Title: Remove all chart data labels from an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove data labels from all charts in a workbook | delete chart series data labels before exporting Excel using Aspose.Cells | C# code to clear point data labels in Excel charts with Aspose.Cells | optimize Excel file size by disabling chart labels in .NET | how to programmatically hide chart data labels in Aspose.Cells workbook
// Tags: Aspose.Cells remove chart data labels | C# clear series data labels in Excel chart | Aspose.Cells hide point data labels | reduce Excel file size by removing chart labels | iterate over worksheets and charts Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemoveChartDataLabels
{
    // The example loads an existing workbook (or creates a sample one), iterates through every worksheet, chart, and series, and sets the DataLabels.IsDeleted flag for each series and individual chart points, effectively removing all data labels before saving the workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_without_datalabels.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists, otherwise create a sample workbook with a chart
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a chart.");
                    workbook = CreateSampleWorkbookWithChart();
                }

                // Remove all data labels from every chart in every worksheet
                RemoveAllDataLabels(workbook);

                // Save the modified workbook
                Console.WriteLine($"Saving workbook without data labels to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Save completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to process.</param>
        private static void RemoveAllDataLabels(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Chart chart in sheet.Charts)
                {
                    // Each chart may contain multiple series
                    foreach (Series series in chart.NSeries)
                    {
                        // The DataLabels object encapsulates all labels for the series.
                        // Setting IsDeleted to true removes the labels from the chart.
                        series.DataLabels.IsDeleted = true;

                        // Additionally, ensure that any per-point data labels are also removed.
                        foreach (ChartPoint point in series.Points)
                        {
                            if (point.DataLabels != null)
                            {
                                point.DataLabels.IsDeleted = true;
                            }
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Creates a simple workbook containing sample data and a column chart.
        /// This method is used when no input file is provided.
        /// </summary>
        /// <returns>A Workbook instance with a chart.</returns>
        private static Workbook CreateSampleWorkbookWithChart()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["A3"].PutValue("B");
            ws.Cells["A4"].PutValue("C");

            ws.Cells["B1"].PutValue("Value");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = ws.Charts[chartIndex];

            // Set data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable data labels initially to demonstrate removal later
            chart.NSeries[0].DataLabels.IsDeleted = false;
            chart.NSeries[0].DataLabels.ShowValue = true;

            return wb;
        }
    }
}
