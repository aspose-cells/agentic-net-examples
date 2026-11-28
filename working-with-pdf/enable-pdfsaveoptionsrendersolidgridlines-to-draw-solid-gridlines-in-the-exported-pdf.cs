// Title: Export an Excel worksheet to PDF with solid gridlines using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export PDF with solid gridlines | Set PdfSaveOptions.RenderSolidGridlines to true in .NET | How to keep Excel gridlines visible in PDF using Aspose.Cells | Enable solid gridlines when saving workbook as PDF in C# | PdfSaveOptions RenderGridlines and RenderSolidGridlines example
// Tags: PdfSaveOptions.RenderSolidGridlines | Aspose.Cells PDF export gridlines | C# Aspose.Cells PDF save options | export Excel to PDF with solid gridlines | solid gridlines rendering Aspose.Cells | gridline visibility PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    // The sample loads or creates an Excel workbook, ensures worksheet gridlines are visible, and uses PdfSaveOptions (via reflection for compatibility) to enable both RenderGridlines and RenderSolidGridlines before saving the workbook as a PDF that displays solid gridlines.
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (change if needed)
            string inputPath = "SampleData.xlsx";
            // Output PDF file path
            string outputPath = "SampleData_WithSolidGridlines.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a sample one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Ensure gridlines are visible
                Worksheet sheet = workbook.Worksheets[0];
                sheet.IsGridlinesVisible = true;

                // Configure PDF save options using reflection (properties may not exist in older versions)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                var renderGridlinesProp = typeof(PdfSaveOptions).GetProperty("RenderGridlines");
                if (renderGridlinesProp != null)
                {
                    renderGridlinesProp.SetValue(pdfOptions, true);
                }

                var renderSolidProp = typeof(PdfSaveOptions).GetProperty("RenderSolidGridlines");
                if (renderSolidProp != null)
                {
                    renderSolidProp.SetValue(pdfOptions, true);
                }

                // Save the workbook as PDF
                Console.WriteLine($"Saving workbook to PDF at \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF saved successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["D1"].PutValue("Total");

            // Data rows
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["D2"].Formula = "=B2*C2";

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(5);
            ws.Cells["C3"].PutValue(0.3);
            ws.Cells["D3"].Formula = "=B3*C3";

            ws.Cells["A4"].PutValue("Orange");
            ws.Cells["B4"].PutValue(8);
            ws.Cells["C4"].PutValue(0.4);
            ws.Cells["D4"].Formula = "=B4*C4";

            // Total row
            ws.Cells["C5"].PutValue("Grand Total:");
            ws.Cells["D5"].Formula = "=SUM(D2:D4)";

            // Header style
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:D1").ApplyStyle(headerStyle, new StyleFlag { All = true });

            // Auto‑fit columns
            ws.AutoFitColumns();

            // Ensure gridlines are visible
            ws.IsGridlinesVisible = true;

            return wb;
        }
    }
}
