// Title: How to create a column chart in Aspose.Cells for .NET and save the workbook as an XLSX file to a custom output folder
// Common Searches: Aspose.Cells C# add column chart and save workbook to specific directory | save workbook with chart as XLSX using Aspose.Cells .NET example | C# Aspose.Cells create chart from range and export to XLSX file | specify output folder when saving Aspose.Cells workbook containing a chart | Aspose.Cells chart NSeries data source example in C#
// Tags: create column chart with Aspose.Cells C# | save workbook to XLSX format using Aspose.Cells | set custom output folder Aspose.Cells Save | define chart NSeries range Aspose.Cells | configure chart title and legend Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts; // Required for Chart, ChartType, LegendPositionType

namespace AsposeCellsChartSave
{
    // The sample determines an output directory (from a command‑line argument or a default "Output" folder), creates a new Workbook, populates cells A1:B5 with month names and sales figures, adds a column chart covering rows 7‑20 and columns A‑H, links the chart to the data range, sets a title and positions the legend at the bottom, and finally saves the workbook as "ChartWorkbook.xlsx" in the chosen directory, handling any errors that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the output directory.
            string outputDir = (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                ? args[0]
                : Path.Combine(Directory.GetCurrentDirectory(), "Output");

            try
            {
                // Ensure the output directory exists.
                Directory.CreateDirectory(outputDir);

                // Create a new workbook.
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet and name it.
                    Worksheet worksheet = workbook.Worksheets[0];
                    worksheet.Name = "Data";

                    // Sample data.
                    string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
                    double[] values = { 1200, 1500, 1800, 1300, 1700 };

                    // Populate cells.
                    for (int i = 0; i < categories.Length; i++)
                    {
                        worksheet.Cells[i, 0].PutValue(categories[i]); // Column A
                        worksheet.Cells[i, 1].PutValue(values[i]);    // Column B
                    }

                    // Define chart position.
                    int chartUpperLeftRow = 7;
                    int chartUpperLeftColumn = 0;
                    int chartLowerRightRow = 20;
                    int chartLowerRightColumn = 7;

                    // Add a column chart. Charts.Add returns the index of the new chart.
                    int chartIndex = worksheet.Charts.Add(
                        ChartType.Column,
                        chartUpperLeftRow,
                        chartUpperLeftColumn,
                        chartLowerRightRow,
                        chartLowerRightColumn);

                    // Retrieve the chart object using the returned index.
                    Chart chart = worksheet.Charts[chartIndex];

                    // Set data source.
                    chart.NSeries.Add("=Data!$B$1:$B$5", true);
                    chart.NSeries.CategoryData = "=Data!$A$1:$A$5";

                    // Chart title and legend.
                    chart.Title.Text = "Monthly Sales";
                    chart.Legend.Position = LegendPositionType.Bottom;

                    // Save the workbook.
                    string outputPath = Path.Combine(outputDir, "ChartWorkbook.xlsx");
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook with chart saved successfully to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
