// Title: Export an Excel workbook with pivot tables to PDF while preserving layout using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export pivot table workbook to PDF with original layout | How to refresh all pivot tables before saving Excel as PDF using Aspose.Cells | Set OnePagePerSheet option in Aspose.Cells PDFSaveOptions for pivot tables | Generate PDF/A-1b compliant PDF from Excel containing pivot tables in .NET | Aspose.Cells C# preserve pivot table formatting when converting to PDF
// Tags: Aspose.Cells PDFSaveOptions OnePagePerSheet | Aspose.Cells refresh pivot tables C# | Aspose.Cells export pivot table to PDF | Aspose.Cells PDF/A-1b compliance | Aspose.Cells calculate workbook formulas

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;          // Required for PivotTable
using Aspose.Cells.Rendering;    // Required for PdfSaveOptions

// The example loads an Excel workbook, refreshes and calculates all pivot tables, recalculates workbook formulas, configures PdfSaveOptions with OnePagePerSheet and PDF/A-1b compliance, and saves the workbook as a PDF while handling missing files and runtime errors.
class Program
{
    static void Main()
    {
        // Paths for input workbook and output PDF
        string inputPath = "PivotTableWorkbook.xlsx";
        string outputPath = "PivotTableWorkbook.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{Path.GetFullPath(inputPath)}'.");
            return;
        }

        try
        {
            // Load the workbook containing the pivot table
            Workbook workbook = new Workbook(inputPath);

            // Refresh and calculate all pivot tables to ensure they reflect the latest data
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (PivotTable pivot in sheet.PivotTables)
                {
                    try
                    {
                        pivot.RefreshData();
                        pivot.CalculateData();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Unable to refresh pivot table '{pivot.Name}' on sheet '{sheet.Name}'. {ex.Message}");
                    }
                }
            }

            // Recalculate any formulas in the workbook
            workbook.CalculateFormula();

            // Configure PDF save options to preserve layout and formatting
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,          // Export each worksheet on a separate PDF page
                Compliance = PdfCompliance.PdfA1b // PDF/A-1b compliance (optional)
            };

            // Save the workbook as PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook exported to PDF at '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine($"Error during PDF export: {ex.Message}");
        }
    }
}
