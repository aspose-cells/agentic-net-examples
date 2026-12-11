// Title: Export a Waterfall chart from an Excel workbook to a high‑resolution PNG file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export waterfall chart to PNG with 300 DPI | How to render an Excel waterfall chart as a high‑resolution PNG in .NET | C# code to save an Excel chart as a PNG image using Aspose.Cells | Set custom DPI when converting an Excel chart to PNG with Aspose.Cells | Generate a PNG image of a Waterfall chart from a workbook programmatically | Export Excel chart to high‑resolution PNG programmatically C#
// Tags: waterfall chart PNG export Aspose.Cells | high‑resolution chart image rendering C# | custom DPI image options Aspose.Cells | Excel chart to PNG conversion .NET | Aspose.Cells ImageOrPrintOptions PNG DPI

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsWaterfallExport
{
    // The example loads or creates an Excel workbook containing a Waterfall chart, locates the chart, configures ImageOrPrintOptions for PNG output at 300 DPI, and exports the chart to a high‑resolution PNG file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            const string sourceFile = "WaterfallSource.xlsx";
            // Path for the exported PNG image.
            const string outputImage = "WaterfallChart.png";

            try
            {
                Workbook workbook;

                // ------------------------------------------------------------
                // Load existing workbook or create a new one with a Waterfall chart
                // ------------------------------------------------------------
                if (File.Exists(sourceFile))
                {
                    Console.WriteLine($"Loading workbook from \"{sourceFile}\"...");
                    workbook = new Workbook(sourceFile);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourceFile}\" not found. Creating a sample workbook with a Waterfall chart.");

                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample data for Waterfall chart
                    // A column – categories, B column – values
                    string[,] data = new string[,]
                    {
                        { "Category", "Value" },
                        { "Start", "1000" },
                        { "Revenue", "3000" },
                        { "Cost", "-1500" },
                        { "Profit", "2500" },
                        { "End", "2500" }
                    };

                    for (int r = 0; r < data.GetLength(0); r++)
                    {
                        for (int c = 0; c < data.GetLength(1); c++)
                        {
                            cells[r, c].PutValue(data[r, c]);
                        }
                    }

                    // Add Waterfall chart (positioned from row 8, column 0 to row 25, column 7)
                    int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 8, 0, 25, 7);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set data range for the series
                    chart.NSeries.Add("B2:B6", true);          // Values
                    chart.NSeries.CategoryData = "A2:A6";      // Categories

                    // Optional: give the chart a title
                    chart.Title.Text = "Sample Waterfall Chart";

                    // Save the workbook so the user can inspect it later (optional)
                    workbook.Save(sourceFile);
                    Console.WriteLine($"Sample workbook saved as \"{sourceFile}\".");
                }

                // ------------------------------------------------------------
                // Locate the Waterfall chart in the workbook
                // ------------------------------------------------------------
                Chart waterfallChart = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (Chart ch in ws.Charts)
                    {
                        if (ch.Type == ChartType.Waterfall)
                        {
                            waterfallChart = ch;
                            break;
                        }
                    }
                    if (waterfallChart != null) break;
                }

                if (waterfallChart == null)
                {
                    Console.WriteLine("No Waterfall chart found in the workbook.");
                    return;
                }

                // ------------------------------------------------------------
                // Configure high‑resolution image options
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300, // DPI
                    VerticalResolution = 300    // DPI
                };

                // ------------------------------------------------------------
                // Export the chart to PNG
                // ------------------------------------------------------------
                waterfallChart.ToImage(outputImage, imgOptions);
                Console.WriteLine($"Waterfall chart exported successfully to \"{outputImage}\" with 300 DPI resolution.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
