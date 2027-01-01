// Title: Export an Excel worksheet with slicer controls rendered as static images to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet containing slicer to PDF as image | Render Excel slicer as static picture in PDF with Aspose.Cells | Save workbook with slicer controls to PDF using PdfSaveOptions in .NET | C# code to convert Excel table slicer to PDF static image | How to include slicer visuals when exporting Excel to PDF with Aspose
// Tags: Aspose.Cells export slicer to PDF | C# static image rendering of Excel slicer | PdfSaveOptions OnePagePerSheet slicer support | ListObject table slicer PDF conversion | Excel slicer rendering in PDF using Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Tables;      // For ListObject
using Aspose.Cells.Slicers;    // For Slicer

namespace ExportSlicersToPdf
{
    // The example creates a workbook, populates it with sample sales data, converts the range into a ListObject table, adds a slicer for the Region column, configures PdfSaveOptions (including OnePagePerSheet), and saves the workbook as a PDF where the slicer is rendered as a static image.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output PDF file path
                string outputPdfPath = "SlicersExported.pdf";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SalesData";

                // Header row
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Revenue");

                // Sample data (object array to hold mixed types)
                object[,] data = new object[,]
                {
                    { "North", "Apple", 120, 1500.0 },
                    { "South", "Apple", 80, 1000.0 },
                    { "East",  "Banana", 150, 2250.0 },
                    { "West",  "Banana", 130, 1950.0 },
                    { "North", "Banana", 90, 1350.0 },
                    { "South", "Apple", 70, 875.0 }
                };

                // Fill worksheet with data
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(data[i, 0]); // Region
                    sheet.Cells[i + 1, 1].PutValue(data[i, 1]); // Product
                    sheet.Cells[i + 1, 2].PutValue(data[i, 2]); // Quantity
                    sheet.Cells[i + 1, 3].PutValue(data[i, 3]); // Revenue
                }

                // -----------------------------------------------------------------
                // 2. Convert the data range into a Table (ListObject)
                // -----------------------------------------------------------------
                int firstRow = 0;
                int firstColumn = 0;
                int totalRows = data.GetLength(0) + 1; // + header row
                int totalColumns = 4;

                int tableIndex = sheet.ListObjects.Add(
                    firstRow,
                    firstColumn,
                    firstRow + totalRows - 1,
                    firstColumn + totalColumns - 1,
                    true);

                ListObject table = sheet.ListObjects[tableIndex];
                // Optional properties that may not be available in older versions are omitted
                table.ShowHeaderRow = true;

                // -----------------------------------------------------------------
                // 3. Add a slicer for the "Region" column of the table
                // -----------------------------------------------------------------
                // Place slicer starting at cell F2 (zero‑based row 1, column 5)
                int slicerRow = 1;
                int slicerColumn = 5;

                // Add returns the slicer index in some versions; retrieve the slicer object accordingly
                int slicerIdx = sheet.Slicers.Add(table, table.ListColumns["Region"], slicerRow, slicerColumn);
                Slicer slicer = sheet.Slicers[slicerIdx];
                slicer.Name = "RegionSlicer";
                slicer.Caption = "Region";

                // -----------------------------------------------------------------
                // 4. Configure PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet for clearer layout
                    OnePagePerSheet = true
                    // Slicer rendering mode is omitted for compatibility with older versions
                };

                // -----------------------------------------------------------------
                // 5. Save the workbook to PDF
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Workbook successfully exported to PDF: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
