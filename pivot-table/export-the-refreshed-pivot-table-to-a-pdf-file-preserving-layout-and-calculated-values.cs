// Title: Refresh Excel Pivot Tables and Export to PDF with Layout Preservation using Aspose.Cells for .NET (C#)
// Common Searches: C# code to refresh all pivot tables in an Excel workbook before saving as PDF with Aspose.Cells | How to preserve worksheet layout when exporting a refreshed pivot table to PDF using Aspose.Cells .NET | Aspose.Cells PDF export options for keeping pivot table calculations intact | Export Excel pivot table to PDF with OnePagePerSheet set to false in C# | Refresh pivot cache and recalculate data then save workbook as PDF using Aspose.Cells
// Tags: refresh pivot cache Aspose.Cells C# | pivot table calculate data Aspose.Cells | PdfSaveOptions OnePagePerSheet false | export workbook to PDF Aspose.Cells .NET | preserve layout PDF export Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;
using Aspose.Cells.LowCode;

namespace ExportPivotToPdf
{
    // The example loads an Excel workbook, refreshes and recalculates every pivot table, forces full formula calculation, configures PdfSaveOptions (OnePagePerSheet = false, PDF/A‑1b compliance) to retain the original appearance, and saves the updated workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportPivotToPdf <input_excel_file> <output_pdf_file>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook (assumes the file exists and is a supported Excel format)
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and refresh any pivot tables found
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // If the worksheet contains pivot tables
                    if (sheet.PivotTables != null && sheet.PivotTables.Count > 0)
                    {
                        foreach (PivotTable pivot in sheet.PivotTables)
                        {
                            // Refresh the pivot cache from the source data
                            pivot.RefreshData();

                            // Recalculate the pivot table values after refresh
                            pivot.CalculateData();

                            // Optional: you can also set additional pivot options here
                            // e.g., pivot.AutofitColumnWidthOnUpdate = true;
                        }
                    }
                }

                // Ensure all formulas are calculated (covers any dependent formulas)
                workbook.CalculateFormula();

                // Prepare PDF save options – preserve layout and calculated values
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on its own page (set to false to allow multi‑page per sheet)
                    OnePagePerSheet = false,

                    // Preserve the original appearance (fonts, colors, borders, etc.)
                    // No additional settings are required for basic layout preservation,
                    // but you can customize compliance, image quality, etc., if needed.
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Pivot tables refreshed and PDF saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
