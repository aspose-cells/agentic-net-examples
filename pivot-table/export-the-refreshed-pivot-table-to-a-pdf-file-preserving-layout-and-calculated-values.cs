// Title: Refresh all Pivot Tables in an Excel workbook and export to PDF with layout preservation using Aspose.Cells for .NET (C#)
// Common Searches: C# code to refresh pivot tables in an Excel file before saving as PDF with Aspose.Cells | How to export a refreshed pivot table to PDF while keeping original layout using Aspose.Cells .NET | Aspose.Cells PDF export preserving worksheet appearance after pivot cache refresh in C# | Save Excel workbook with updated pivot calculations to PDF using Aspose.Cells PDFSaveOptions | Export refreshed pivot tables to PDF without one-page-per-sheet using Aspose.Cells
// Tags: refresh pivot tables Aspose.Cells C# | export workbook to PDF Aspose.Cells | preserve layout PDFSaveOptions Aspose.Cells | pivot cache refresh Aspose.Cells | calculate pivot data Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

namespace ExportRefreshedPivotToPdf
{
    // The example loads an Excel workbook, iterates through each worksheet to refresh and recalculate all pivot tables, configures PdfSaveOptions to maintain the original appearance (including PDF/A-1b compliance and disabling one-page-per-sheet), and saves the updated workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "refreshed_pivot.pdf";

            try
            {
                // Load the workbook that contains the pivot table
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and refresh each pivot table
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // If the worksheet has no pivot tables, continue
                    if (sheet.PivotTables == null || sheet.PivotTables.Count == 0)
                        continue;

                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        // Refresh the pivot cache from the source data
                        pivot.RefreshData();

                        // Recalculate the pivot table based on the refreshed cache
                        pivot.CalculateData();
                    }
                }

                // Configure PDF save options to preserve layout
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on a separate page (optional)
                    OnePagePerSheet = false,

                    // Preserve the exact appearance of the workbook
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook (with refreshed pivot tables) as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Pivot tables refreshed and PDF saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
