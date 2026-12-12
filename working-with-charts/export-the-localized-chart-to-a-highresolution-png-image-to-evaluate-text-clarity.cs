// Title: Export a localized Excel chart to a high‑resolution PNG file with custom DPI using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel chart with Chinese title to PNG at 300 DPI | How to render a localized chart as a high‑resolution PNG using Aspose.Cells .NET | Aspose.Cells chart ToImage high DPI PNG with Unicode text | Generate PNG image of Excel chart with custom resolution in C# | Export Excel chart containing non‑Latin characters to high‑quality PNG using Aspose.Cells
// Tags: Aspose.Cells chart image high DPI PNG | C# export localized Excel chart | Unicode chart title PNG rendering | custom DPI chart export .NET | Excel chart to high‑resolution image Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ExportLocalizedChartHighRes
{
    // The sample program checks command‑line arguments, creates a workbook with a Chinese‑labeled column chart if needed, loads the workbook, obtains the first chart (or creates one), ensures a localized title is present, configures ImageOrPrintOptions for PNG with a configurable DPI (default 300), and exports the chart to a high‑resolution PNG file while handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 2)
                {
                    Console.WriteLine("Insufficient arguments.");
                    Console.WriteLine("Usage: ExportLocalizedChartHighRes.exe <inputExcelPath> <outputPngPath> [dpi]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                int dpi = 300; // default high resolution

                if (args.Length >= 3 && int.TryParse(args[2], out int parsedDpi) && parsedDpi > 0)
                {
                    dpi = parsedDpi;
                }

                // Validate input file
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    Console.WriteLine("Creating a sample workbook with a chart instead.");

                    // Create a sample workbook with data and a chart
                    Workbook sampleWb = new Workbook();
                    Worksheet sheet = sampleWb.Worksheets[0];

                    // Sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("产品A"); // Chinese characters
                    sheet.Cells["A3"].PutValue("产品B");
                    sheet.Cells["A4"].PutValue("产品C");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["B3"].PutValue(80);
                    sheet.Cells["B4"].PutValue(150);

                    // Add a column chart
                    int chartIdx = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIdx];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";

                    // Localized title
                    chart.Title.Text = "销售额统计"; // "Sales Statistics" in Chinese
                    chart.Title.Font.IsBold = true;
                    chart.Title.Font.Size = 14;

                    // Save the sample workbook to the input path so the rest of the code can work uniformly
                    sampleWb.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at {inputPath}");
                }

                // Load the workbook (whether original or newly created)
                Workbook wb = new Workbook(inputPath);
                Worksheet ws = wb.Worksheets[0];

                // Locate the first chart; if none, create one
                Chart targetChart = null;
                if (ws.Charts.Count > 0)
                {
                    targetChart = ws.Charts[0];
                }
                else
                {
                    Console.WriteLine("No chart found in the worksheet. Creating a default chart.");

                    // Add sample data if worksheet is empty
                    if (ws.Cells.MaxDataRow < 1 || ws.Cells.MaxDataColumn < 1)
                    {
                        ws.Cells["A1"].PutValue("Category");
                        ws.Cells["B1"].PutValue("Value");
                        ws.Cells["A2"].PutValue("Item 1");
                        ws.Cells["A3"].PutValue("Item 2");
                        ws.Cells["A4"].PutValue("Item 3");
                        ws.Cells["B2"].PutValue(10);
                        ws.Cells["B3"].PutValue(20);
                        ws.Cells["B4"].PutValue(30);
                    }

                    int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    targetChart = ws.Charts[chartIdx];
                    targetChart.NSeries.Add("B2:B4", true);
                    targetChart.NSeries.CategoryData = "A2:A4";
                }

                // Ensure the chart has a localized title for clarity testing
                if (string.IsNullOrWhiteSpace(targetChart.Title.Text))
                {
                    targetChart.Title.Text = "Localized Chart Title – 示例标题";
                }

                // Configure high‑resolution image options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = dpi,
                    VerticalResolution = dpi,
                    // Optional: set background to white to avoid transparency issues
                    Transparent = false
                };

                // Export the chart to PNG
                targetChart.ToImage(outputPath, imgOptions);

                Console.WriteLine($"Chart exported successfully to '{outputPath}' with resolution {dpi} DPI.");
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
