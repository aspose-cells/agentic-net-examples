using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsSheetSetPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path – change as needed or pass as first argument
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Output directory for PDFs
            string outputDir = Path.Combine(Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(), "PdfOutputs");
            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create output directory \"{outputDir}\": {ex.Message}");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            int sheetCount = workbook.Worksheets.Count;
            Console.WriteLine($"Workbook loaded. Contains {sheetCount} worksheet(s).");

            for (int i = 0; i < sheetCount; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];
                string sheetName = sheet.Name;

                // Build a safe file name for the PDF
                string safeSheetName = GetSafeFileName(sheetName);
                string pdfPath = Path.Combine(outputDir, $"{safeSheetName}.pdf");

                // Configure PDF save options to include only the current sheet
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // SheetSet constructor accepts a params int[] – we pass the current index
                    SheetSet = new SheetSet(i)
                };

                try
                {
                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Saved sheet \"{sheetName}\" as PDF: {pdfPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to save sheet \"{sheetName}\" to PDF: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}