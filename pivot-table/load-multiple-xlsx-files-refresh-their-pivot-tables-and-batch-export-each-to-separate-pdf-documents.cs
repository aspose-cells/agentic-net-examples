// Title: Batch refresh all pivot tables in multiple XLSX workbooks and export each workbook to a separate PDF using Aspose.Cells for .NET
// Common Searches: C# program to load all .xlsx files from a folder, refresh pivot tables and save as PDF with Aspose.Cells | How to refresh pivot tables in every worksheet before converting Excel to PDF in .NET | Batch process Excel files to update pivots and generate individual PDF files using Aspose.Cells | Aspose.Cells RefreshPivotTables method for multiple workbooks and PDF export example | Automate pivot table refresh and PDF conversion for a directory of Excel files in C#
// Tags: aspocells refreshpivottables batch conversion | excel pivot table refresh c# | xlsx to pdf conversion aspocells | multiple workbook processing aspocells | pivot table recalculation before pdf export

using System;
using System.IO;
using Aspose.Cells;

namespace PivotTablePdfBatchExport
{
    // The C# utility scans a specified folder for .xlsx files, loads each workbook with Aspose.Cells, refreshes all pivot tables across all worksheets, recalculates formulas, and saves each workbook as an individual PDF document.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: PivotTablePdfBatchExport <source_folder_path>");
                return;
            }

            string sourceFolder = args[0];

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Error: The folder \"{sourceFolder}\" does not exist.");
                return;
            }

            string[] xlsxFiles = Directory.GetFiles(sourceFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in \"{sourceFolder}\".");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s). Processing...");

            foreach (string xlsxPath in xlsxFiles)
            {
                try
                {
                    string pdfPath = Path.ChangeExtension(xlsxPath, ".pdf");
                    RefreshPivotTablesAndExportPdf(xlsxPath, pdfPath);
                    Console.WriteLine($"Successfully exported \"{Path.GetFileName(pdfPath)}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(xlsxPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <param name="inputXlsxPath">Full path to the source XLSX file.</param>
        /// <param name="outputPdfPath">Full path where the PDF will be saved.</param>
        private static void RefreshPivotTablesAndExportPdf(string inputXlsxPath, string outputPdfPath)
        {
            // Verify the source file exists to avoid FileNotFoundException.
            if (!File.Exists(inputXlsxPath))
                throw new FileNotFoundException($"Input file not found: {inputXlsxPath}");

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputXlsxPath);

                // Refresh all pivot tables in all worksheets.
                workbook.Worksheets.RefreshPivotTables();

                // Recalculate formulas that may affect pivot data.
                workbook.CalculateFormula();

                // Save the workbook as PDF.
                workbook.Save(outputPdfPath, SaveFormat.Pdf);
            }
            catch (Exception)
            {
                // Rethrow to let the caller handle logging.
                throw;
            }
        }
    }
}
