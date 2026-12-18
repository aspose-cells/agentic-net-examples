// Title: Create an Excel timeline with a pivot table and export it as a PNG image using Aspose.Cells for .NET (C#)
// Common Searches: how to render an Excel worksheet with a timeline control to PNG using Aspose.Cells C# | Aspose.Cells C# export pivot table timeline as single-page PNG image | save timeline view from an Excel workbook to a PNG file with Aspose.Cells .NET | C# generate timeline from pivot data and convert to PNG using Aspose.Cells | render worksheet to PNG with one page per sheet Aspose.Cells
// Tags: render worksheet to PNG Aspose.Cells | timeline control export to image C# | pivot table timeline image generation | single page Excel to PNG Aspose.Cells | Aspose.Cells timeline rendering .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

namespace TimelineToImageDemo
{
    // The sample creates a workbook, fills it with ship‑date and sales data, builds a pivot table, adds a timeline control for the date field, fits the sheet to a single page, and uses SheetRender with PNG options to generate a timeline image while also saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data
                sheet.Cells["A1"].PutValue("Ship Date");
                sheet.Cells["B1"].PutValue("Sales");

                sheet.Cells["A2"].PutValue(new DateTime(2023, 1, 5));
                sheet.Cells["B2"].PutValue(1500);
                sheet.Cells["A3"].PutValue(new DateTime(2023, 1, 15));
                sheet.Cells["B3"].PutValue(2300);
                sheet.Cells["A4"].PutValue(new DateTime(2023, 2, 3));
                sheet.Cells["B4"].PutValue(1800);
                sheet.Cells["A5"].PutValue(new DateTime(2023, 2, 20));
                sheet.Cells["B5"].PutValue(2100);
                sheet.Cells["A6"].PutValue(new DateTime(2023, 3, 10));
                sheet.Cells["B6"].PutValue(2500);

                // Create a pivot table (using the obsolete overload is acceptable; it still compiles)
                int pivotIndex = sheet.PivotTables.Add("A1:B6", "D3", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Ship Date");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh the pivot cache to load data
                pivotTable.PivotCache.Refresh();

                // Add a timeline control for the "Ship Date" field
                sheet.Timelines.Add(pivotTable, 0, 0, "Ship Date");

                // Fit the worksheet to a single page
                sheet.PageSetup.SetFitToPages(1, 1);

                // Prepare image options for PNG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 96,
                    VerticalResolution = 96,
                    OnePagePerSheet = true
                };

                // Render the worksheet to an image
                SheetRender sheetRender = new SheetRender(sheet, imgOptions);
                int pageCount = sheetRender.PageCount;
                Console.WriteLine($"Worksheet rendered into {pageCount} page(s).");

                // Save the rendered page as PNG
                string outputImagePath = "timeline.png";
                sheetRender.ToImage(0, outputImagePath);
                Console.WriteLine($"Timeline image saved to: {Path.GetFullPath(outputImagePath)}");

                // Save the workbook (optional)
                string workbookPath = "TimelineDemo.xlsx";
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to: {Path.GetFullPath(workbookPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the timeline image:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
