// Title: Create a composite PNG by overlaying an Excel chart and a data table using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to PNG and merge with table image | how to combine chart picture and worksheet range image into one PNG using Aspose.Cells | C# generate composite image of Excel chart and data table with Aspose.Cells | Aspose.Cells render range as PNG and overlay with chart picture programmatically | merge two PNG files created from Excel chart and table in a workbook using Aspose.Cells
// Tags: chart image export PNG Aspose.Cells | worksheet range rendering PNG Aspose.Cells | picture insertion into worksheet Aspose.Cells | image overlay within Excel workbook Aspose.Cells | composite visualization generation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartTableComposite
{
    // The example creates a workbook with sample data, adds a column chart, exports the chart and a selected data range to separate PNG files, inserts both images as pictures into a new worksheet, and finally renders that worksheet to produce a single composite PNG that combines the chart and the data table.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file names (can be overridden by command‑line arguments)
            string workbookPath = args.Length > 0 ? args[0] : "DataChart.xlsx";
            string chartImagePath = "chart.png";
            string tableImagePath = "table.png";
            string compositeImagePath = "composite.png";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook, fill data, and add a chart
                // -----------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Fill sample data for the chart
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["A3"].PutValue("Orange");
                ws.Cells["B3"].PutValue(80);
                ws.Cells["A4"].PutValue("Banana");
                ws.Cells["B4"].PutValue(150);

                // Add a column chart
                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 15);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Fruit Sales";

                // Save the workbook (optional, for inspection)
                wb.Save(workbookPath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Export the chart to a PNG image
                // -----------------------------------------------------------------
                ImageOrPrintOptions chartOpts = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                };
                chart.ToImage(chartImagePath, chartOpts);
                Console.WriteLine($"Chart image saved to '{chartImagePath}'.");

                // -----------------------------------------------------------------
                // 3. Render the data table (range A1:B4) to a PNG image
                // -----------------------------------------------------------------
                // Create a temporary workbook that contains only the table range
                Workbook tableWb = new Workbook();
                Worksheet tableWs = tableWb.Worksheets[0];

                // Copy the range from the original worksheet
                Aspose.Cells.Range srcRange = ws.Cells.CreateRange("A1:B4");
                srcRange.Copy(tableWs.Cells.CreateRange("A1"));

                // Adjust column widths for better appearance
                tableWs.Cells.SetColumnWidth(0, 15);
                tableWs.Cells.SetColumnWidth(1, 12);

                // Set the print area to the table range and fit it to one page
                tableWs.PageSetup.PrintArea = "A1:B4";
                tableWs.PageSetup.SetFitToPages(1, 1);

                ImageOrPrintOptions tableOpts = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 150,
                    VerticalResolution = 150,
                    OnePagePerSheet = true
                };
                SheetRender tableRender = new SheetRender(tableWs, tableOpts);
                tableRender.ToImage(0, tableImagePath);
                Console.WriteLine($"Table image saved to '{tableImagePath}'.");

                // -----------------------------------------------------------------
                // 4. Combine the two images into a composite visualization
                //    (using a new workbook to avoid System.Drawing)
                // -----------------------------------------------------------------
                Workbook compositeWb = new Workbook();
                Worksheet compositeWs = compositeWb.Worksheets[0];

                // Insert the chart picture at the top‑left corner
                compositeWs.Pictures.Add(0, 0, chartImagePath);

                // Insert the table picture near the bottom‑right corner
                // Row and column indices are chosen to place it below the chart
                compositeWs.Pictures.Add(25, 10, tableImagePath);

                // Fit the composite sheet to a single page
                compositeWs.PageSetup.SetFitToPages(1, 1);

                // Render the composite worksheet to an image file
                ImageOrPrintOptions compositeOpts = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                };
                SheetRender compositeRender = new SheetRender(compositeWs, compositeOpts);
                compositeRender.ToImage(0, compositeImagePath);
                Console.WriteLine($"Composite image saved to '{compositeImagePath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
