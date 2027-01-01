// Title: Convert an Excel workbook to PDF with A3 paper size using LightCells API in Aspose.Cells for .NET
// Common Searches: how to export Excel to PDF with A3 paper size using Aspose.Cells LightCells in C# | C# Aspose.Cells LightCellsDataProvider save workbook as PDF with custom printer settings | set default printer paper size to A3 before PDF conversion with Aspose.Cells .NET | using LightCells mode to generate PDF/A-1b from Excel in C# | temporary XLS file with LightCells then convert to PDF Aspose.Cells example
// Tags: LightCellsDataProvider PDF conversion C# | set printer paper size A3 Aspose.Cells | save workbook in LightCells mode | intermediate XLS file LightCells | PdfSaveOptions PDF/A-1b one page per sheet

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LightCellsPdfDemo
{
    // The sample loads an existing Excel workbook, changes its default printer paper size to A3, saves it in LightCells mode to a temporary XLS file via a SimpleLightCellsProvider, then reloads that file and converts it to a PDF/A‑1b document with one page per sheet, finally cleaning up the temporary file.
    class Program
    {
        // Simple LightCellsDataProvider implementation
        private class SimpleLightCellsProvider : LightCellsDataProvider
        {
            public bool IsGatherString() => true;

            // Process all rows and cells
            public int NextRow() => 0;
            public int NextCell() => 0;

            public void StartRow(Row row) { /* No custom row handling */ }

            public void StartCell(Cell cell) { /* No custom cell handling */ }

            public bool StartSheet(int sheetIndex) => true; // Process all sheets
        }

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: LightCellsPdfDemo <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook (standard loading; LightCells is a
                //    saving‑mode feature, not a loading feature)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 2. Set the default printer paper size to A3
                // ------------------------------------------------------------
                workbook.Settings.PaperSize = PaperSizeType.PaperA3;
                Console.WriteLine($"Paper size set to: {workbook.Settings.PaperSize}");

                // ------------------------------------------------------------
                // 3. Save the workbook to PDF using LightCells mode.
                //    Save to an intermediate XLS in LightCells mode, then convert to PDF.
                // ------------------------------------------------------------

                // 3a. Define LightCellsDataProvider (already defined as SimpleLightCellsProvider)

                // 3b. Save to an intermediate XLS using LightCells mode
                string tempXlsPath = Path.GetTempFileName().Replace(".tmp", ".xls");
                XlsSaveOptions xlsOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = new SimpleLightCellsProvider()
                };
                workbook.Save(tempXlsPath, xlsOptions);
                Console.WriteLine($"Intermediate XLS saved (LightCells mode) to: {tempXlsPath}");

                // 3c. Load the intermediate XLS and convert to PDF
                Workbook lightWorkbook = new Workbook(tempXlsPath);
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };
                lightWorkbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved to: {outputPath}");

                // Clean up temporary file
                if (File.Exists(tempXlsPath))
                {
                    File.Delete(tempXlsPath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
