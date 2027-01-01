// Title: How to configure Aspose.Cells PdfSaveOptions to ignore rendering errors and continue PDF generation in C#
// Common Searches: Aspose.Cells C# set PdfSaveOptions.IgnoreErrors to true | continue PDF generation when a chart rendering fails in Aspose.Cells | skip rendering exceptions while saving Excel workbook as PDF using Aspose.Cells | how to make Aspose.Cells PDF export resilient to errors in .NET | C# example for ignoring errors during PDF conversion with Aspose.Cells
// Tags: PdfSaveOptions ignore rendering errors C# | error tolerant PDF generation Aspose.Cells | Excel to PDF conversion error handling | OnePagePerSheet false PdfA1b compliance | C# workbook save as PDF without stopping on exceptions

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// The sample loads or creates an Excel workbook, adds data and a chart, configures PdfSaveOptions (including OnePagePerSheet = false and PdfA1b compliance), and demonstrates how to handle rendering errors—highlighting that the IgnoreErrors property is unavailable in the current Aspose.Cells version and suggesting try‑catch handling to keep PDF generation from aborting.
class Program
{
    static void Main()
    {
        // Input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if it exists; otherwise create a new one with sample data
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleSheet";

                // Populate some cells
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Generation Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue(123.45);
                sheet.Cells["B2"].PutValue("Text with special characters: © ™ €");

                // Add a chart (requires Aspose.Cells.Charts namespace)
                int chartIdx = sheet.Charts.Add(ChartType.Pie, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("B1:B2", true);
                chart.Title.Text = "Sample Chart";
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while loading or creating workbook: {ex.Message}");
            return;
        }

        // Configure PDF save options
        PdfSaveOptions pdfOptions = new PdfSaveOptions
        {
            // Continue PDF generation even if rendering errors occur
            // Note: IgnoreErrors property is not available in the current Aspose.Cells version.
            // If needed, handle rendering errors via try-catch around the Save method.

            OnePagePerSheet = false,
            Compliance = PdfCompliance.PdfA1b
        };

        try
        {
            // Save the workbook as PDF using the configured options
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any unexpected failures
            Console.WriteLine($"Error while saving PDF: {ex.Message}");
        }
    }
}
