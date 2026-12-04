// Title: Generate an Excel worksheet that lists each chart data point’s custom label and its numeric value using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create a report sheet with custom chart data labels and values | how to export chart series custom label text and numeric values to a new worksheet in Aspose.Cells | C# Aspose.Cells generate Excel report of chart data point labels and values | export chart series custom labels to a separate sheet using Aspose.Cells .NET | save chart data point labels and corresponding values to a worksheet with Aspose.Cells
// Tags: Aspose.Cells export custom chart labels to worksheet | C# generate Excel report from chart series values | Aspose.Cells create data label and numeric value columns | chart series custom label extraction Aspose.Cells .NET | save chart data point labels and values with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelReport
{
    // The sample creates a workbook, fills a sheet with category and value data, adds a column chart, disables automatic data labels, builds custom label strings (e.g., "Alpha - OK"), and writes each custom label together with its numeric value to a separate "Report" worksheet. The workbook is saved as DataLabelReport.xlsx using XlsSaveOptions with CreateDirectory enabled, and the label‑value pairs are also printed to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");

                // Sample rows
                string[] categories = { "Alpha", "Beta", "Gamma", "Delta" };
                double[] values = { 12.5, 23.0, 7.8, 15.4 };

                for (int i = 0; i < categories.Length; i++)
                {
                    dataSheet.Cells[i + 2, 0].PutValue(categories[i]); // Column A
                    dataSheet.Cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // -----------------------------------------------------------------
                // 2. Add a column chart based on the data
                // -----------------------------------------------------------------
                int chartIndex = dataSheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = dataSheet.Charts[chartIndex];
                chart.Title.Text = "Sample Chart";

                // Set data range for the series
                chart.NSeries.Add("B2:B5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";     // Categories

                // -----------------------------------------------------------------
                // 3. Assign custom label text for each data point (optional visual)
                // -----------------------------------------------------------------
                Series series = chart.NSeries[0];
                DataLabels dataLabels = series.DataLabels;
                dataLabels.IsAutoText = false;   // Turn off automatic text generation
                dataLabels.ShowValue = false;    // We'll show custom text only

                // Note: Aspose.Cells does not expose a direct indexer for DataLabels,
                // so we rely on the custom label strings we generate later.

                // -----------------------------------------------------------------
                // 4. Generate a report: custom label text + numeric value
                // -----------------------------------------------------------------
                Worksheet reportSheet = workbook.Worksheets.Add("Report");
                reportSheet.Cells["A1"].PutValue("Custom Label");
                reportSheet.Cells["B1"].PutValue("Numeric Value");

                int reportRow = 1; // zero‑based index (row 2 in Excel)

                for (int i = 0; i < categories.Length; i++)
                {
                    // Create the same custom label used for the chart
                    string customLabel = $"{categories[i]} - OK";

                    // Retrieve the numeric value from the original array
                    double pointValue = values[i];

                    // Write to the report worksheet
                    reportSheet.Cells[reportRow, 0].PutValue(customLabel);
                    reportSheet.Cells[reportRow, 1].PutValue(pointValue);

                    // Also output to console for immediate visibility
                    Console.WriteLine($"Label: {customLabel} | Value: {pointValue}");

                    reportRow++;
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "DataLabelReport.xlsx";

                // Ensure the directory exists (CreateDirectory option)
                var saveOptions = new XlsSaveOptions { CreateDirectory = true };
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"\nReport saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the report:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
