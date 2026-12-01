// Title: C# program to refresh all pivot tables in multiple XLSX workbooks and export each workbook as a separate PDF using Aspose.Cells
// Common Searches: C# refresh pivot tables in a folder of Excel files with Aspose.Cells | How to batch convert refreshed XLSX workbooks to PDF in .NET | Aspose.Cells code to iterate over .xlsx files, update pivots and save as PDF | Programmatically refresh all pivot tables and export Excel to PDF using Aspose.Cells | Batch process multiple Excel files: pivot refresh and PDF export in C#
// Tags: refresh pivot tables Aspose.Cells C# | batch XLSX to PDF conversion Aspose.Cells | iterate Excel files pivot refresh .NET | save workbook as PDF Aspose.Cells | process multiple Excel workbooks programmatically

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshAndPdfExport
{
    // The C# utility scans a specified directory for .xlsx files, loads each workbook with Aspose.Cells, iterates through every worksheet to refresh each pivot table using RefreshData and CalculateData, and then saves the updated workbook as an individual PDF file in an output folder. It includes folder validation, non‑recursive file collection, and per‑file error handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output directories
                string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
                string outputFolder = args.Length > 1 ? args[1] : Directory.GetCurrentDirectory();

                if (!Directory.Exists(inputFolder))
                {
                    Console.WriteLine($"Input folder does not exist: {inputFolder}");
                    return;
                }

                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                }

                // Gather all .xlsx files in the input folder (non‑recursive)
                string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                if (xlsxFiles.Length == 0)
                {
                    Console.WriteLine($"No XLSX files found in folder: {inputFolder}");
                    return;
                }

                Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s). Processing...");

                foreach (string xlsxPath in xlsxFiles)
                {
                    try
                    {
                        // Load workbook
                        Workbook workbook = new Workbook(xlsxPath);

                        // Refresh all pivot tables in every worksheet
                        RefreshAllPivotTables(workbook);

                        // Determine output PDF file name (same base name, .pdf extension)
                        string pdfFileName = Path.GetFileNameWithoutExtension(xlsxPath) + ".pdf";
                        string pdfPath = Path.Combine(outputFolder, pdfFileName);

                        // Save as PDF
                        workbook.Save(pdfPath, SaveFormat.Pdf);

                        Console.WriteLine($"Successfully exported '{Path.GetFileName(xlsxPath)}' to PDF: {pdfFileName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing file '{Path.GetFileName(xlsxPath)}': {ex.Message}");
                    }
                }

                Console.WriteLine("Batch processing completed.");
            }
            catch (Exception outerEx)
            {
                Console.WriteLine($"Fatal error: {outerEx.Message}");
            }
        }

        /// <summary>
        /// Iterates through all worksheets and refreshes each pivot table.
        /// </summary>
        /// <param name="workbook">The workbook containing the pivot tables.</param>
        private static void RefreshAllPivotTables(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // PivotTables collection may be empty; safe to iterate regardless
                foreach (PivotTable pivot in sheet.PivotTables)
                {
                    // Refresh the underlying data source
                    pivot.RefreshData();

                    // Recalculate the pivot table (e.g., totals, subtotals)
                    pivot.CalculateData();
                }
            }
        }
    }
}
