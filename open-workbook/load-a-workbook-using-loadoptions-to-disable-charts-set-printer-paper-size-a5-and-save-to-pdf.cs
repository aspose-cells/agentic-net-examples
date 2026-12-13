// Title: Load an XLSX workbook, remove all charts, set printer paper size to A5, and export to PDF with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load workbook without charts and save as PDF | How to set default printer paper size to A5 when converting Excel to PDF using Aspose.Cells | Remove all charts from an Excel file programmatically with Aspose.Cells in .NET | Aspose.Cells PDF/A-1b compliance settings in C# | Create LoadOptions for XLSX and disable chart loading in Aspose.Cells
// Tags: disable chart loading Aspose.Cells LoadOptions | printer paper size A5 setting Aspose.Cells | PDF export PdfSaveOptions Aspose.Cells C# | PDF/A-1b compliance Aspose.Cells | clear worksheet charts Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsLoadDisableCharts
{
    // The example verifies the input XLSX file, creates LoadOptions for the XLSX format, loads the workbook, clears all charts from each worksheet, sets the default printer paper size to A5, configures PdfSaveOptions with PDF/A-1b compliance, ensures the output directory exists, and saves the workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Create LoadOptions for XLSX format.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook with the configured LoadOptions.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // -----------------------------------------------------------------
                // 3. Remove all charts (alternative to using LoadDataFilter which may
                //    not be available in some library versions).
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.Charts.Clear();
                }

                // -----------------------------------------------------------------
                // 4. Set the default printer paper size to A5.
                // -----------------------------------------------------------------
                workbook.Settings.PaperSize = PaperSizeType.PaperA5;

                // -----------------------------------------------------------------
                // 5. Prepare PDF save options (optional – customize as needed).
                // -----------------------------------------------------------------
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as PDF.
                // -----------------------------------------------------------------
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, pdfSaveOptions);

                Console.WriteLine($"Workbook loaded (charts removed), paper size set to A5, and saved as PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
