// Title: Hide all-zero series in multiple Excel charts using Aspose.Cells chart filtering API in C#
// Common Searches: Aspose.Cells C# hide chart series that contain only zeros | filter out zero-value series from all charts in an Excel workbook using Aspose.Cells | programmatically remove empty series from Excel charts with Aspose.Cells .NET | set Series.IsFiltered for all-zero data in multiple charts Aspose.Cells | iterate worksheets and filter zero series in Aspose.Cells charts using C#
// Tags: chart series filtering Aspose.Cells C# | hide zero-value series Excel chart Aspose.Cells | Series.IsFiltered property usage | process multiple charts workbook Aspose.Cells | filter all-zero data series in Excel with .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartFilteringDemo
{
    // The example loads (or creates) an Excel workbook, walks through every worksheet and each chart, calculates chart data, checks each series for all-zero values, sets `Series.IsFiltered = true` on those series, and saves the modified workbook with a 'Filtered_' prefix.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook. Use first argument if supplied, otherwise a default name.
            string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

            try
            {
                // If the workbook does not exist, create a sample one with data and multiple charts.
                if (!File.Exists(workbookPath))
                {
                    CreateSampleWorkbook(workbookPath);
                    Console.WriteLine($"Sample workbook created at '{workbookPath}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook '{workbookPath}' loaded successfully.");

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts on the worksheet.
                    foreach (Chart chart in sheet.Charts)
                    {
                        try
                        {
                            // Ensure the chart is calculated so that PointValues are populated.
                            chart.Calculate();

                            // Iterate through each series in the chart.
                            foreach (Series series in chart.NSeries)
                            {
                                // Retrieve the actual plotted values for the series.
                                ChartDataValue[] pointValues = series.PointValues;

                                // If there are no values, skip this series.
                                if (pointValues == null || pointValues.Length == 0)
                                    continue;

                                // Determine whether all numeric points are zero.
                                bool allZero = true;
                                foreach (ChartDataValue val in pointValues)
                                {
                                    // Use a tolerance to avoid floating‑point noise.
                                    if (Math.Abs(val.DoubleValue) > 1e-10)
                                    {
                                        allZero = false;
                                        break;
                                    }
                                }

                                // If the series consists solely of zero values, hide it by filtering.
                                if (allZero)
                                {
                                    series.IsFiltered = true;
                                    Console.WriteLine($"Series '{series.Name}' in chart '{chart.Name}' (Sheet: '{sheet.Name}') was filtered (all zero values).");
                                }
                            }

                            // Optionally, you can inspect the filtered series collection.
                            SeriesCollection filtered = chart.FilteredNSeries;
                            Console.WriteLine($"Chart '{chart.Name}' now has {filtered.Count} filtered series.");
                        }
                        catch (Exception exChart)
                        {
                            Console.WriteLine($"Error processing chart '{chart.Name}' on sheet '{sheet.Name}': {exChart.Message}");
                        }
                    }
                }

                // Save the modified workbook.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? "",
                    "Filtered_" + Path.GetFileName(workbookPath));

                workbook.Save(outputPath);
                Console.WriteLine($"Filtered workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Series1");
            cells["C1"].PutValue("Series2");
            cells["D1"].PutValue("SeriesZero");

            // Sample data (rows 2‑6)
            string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
            int[] series1 = { 10, 20, 30, 40, 50 };
            int[] series2 = { 15, 25, 35, 45, 55 };
            int[] seriesZero = { 0, 0, 0, 0, 0 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Excel rows are 1‑based; Cells index is zero‑based.
                cells[$"A{row}"].PutValue(categories[i]);
                cells[$"B{row}"].PutValue(series1[i]);
                cells[$"C{row}"].PutValue(series2[i]);
                cells[$"D{row}"].PutValue(seriesZero[i]);
            }

            // First chart (Column)
            int chartIdx1 = ws.Charts.Add(ChartType.Column, 7, 0, 22, 8);
            Chart chart1 = ws.Charts[chartIdx1];
            chart1.NSeries.Add("B2:B6", true);
            chart1.NSeries.Add("C2:C6", true);
            chart1.NSeries.Add("D2:D6", true);
            chart1.NSeries.CategoryData = "A2:A6";
            chart1.Title.Text = "Demo Chart 1";

            // Second chart (Line)
            int chartIdx2 = ws.Charts.Add(ChartType.Line, 24, 0, 39, 8);
            Chart chart2 = ws.Charts[chartIdx2];
            chart2.NSeries.Add("B2:B6", true);
            chart2.NSeries.Add("D2:D6", true); // This series is all zeros.
            chart2.NSeries.CategoryData = "A2:A6";
            chart2.Title.Text = "Demo Chart 2";

            wb.Save(path);
        }
    }
}
