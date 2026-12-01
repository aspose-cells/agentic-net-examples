// Title: Split an Excel workbook into individual PDF files per worksheet with safe filenames using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export each worksheet to a separate PDF file | How to generate a PDF for every sheet in an Excel workbook using Aspose.Cells .NET | Save Excel worksheets as individual PDFs with custom file names in C# | Aspose.Cells hide other sheets when saving a single worksheet to PDF | Create filesystem‑safe PDF filenames from worksheet names in C#
// Tags: export worksheet to PDF Aspose.Cells | individual PDF per Excel sheet C# | PdfSaveOptions OnePagePerSheet Aspose.Cells | safe file name generation C# | temporarily hide worksheets Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SplitPdfPerWorksheet
{
    // The example loads an Excel workbook, iterates through its worksheets, temporarily hides all non‑target sheets, and saves each visible sheet as a separate PDF using Aspose.Cells. PdfSaveOptions are configured (OnePagePerSheet and PDF/A‑1b compliance) and the output files are named with a filesystem‑safe version of each worksheet's name.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SplitPdfPerWorksheet <input_excel_path> <output_folder>");
                return;
            }

            string inputExcelPath = args[0];
            string outputFolder = args[1];

            // Verify input file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file \"{inputExcelPath}\" does not exist.");
                return;
            }

            // Ensure output folder exists
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Loop through each worksheet and save it as an individual PDF
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];

                    // Build a safe file name: replace invalid path characters
                    string safeSheetName = GetSafeFileName(sheet.Name);
                    string outputPdfPath = Path.Combine(outputFolder, $"{safeSheetName}.pdf");

                    // Configure PDF save options (customize as needed)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example: set compliance level, you can adjust or remove
                        Compliance = PdfCompliance.PdfA1b,
                        // Ensure each worksheet is saved on a single page (optional)
                        OnePagePerSheet = true
                    };

                    // Save only the current worksheet to PDF
                    // The Save method with PdfSaveOptions saves the whole workbook,
                    // so we temporarily hide all other sheets.
                    HideAllWorksheetsExcept(workbook, i);
                    workbook.Save(outputPdfPath, pdfOptions);
                    UnhideAllWorksheets(workbook);

                    Console.WriteLine($"Saved worksheet \"{sheet.Name}\" to \"{outputPdfPath}\"");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void HideAllWorksheetsExcept(Workbook workbook, int visibleSheetIndex)
        {
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                workbook.Worksheets[i].IsVisible = i == visibleSheetIndex;
            }
        }

        /// <summary>
        /// Restores visibility of all worksheets after a single‑sheet PDF export.
        /// </summary>
        private static void UnhideAllWorksheets(Workbook workbook)
        {
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                workbook.Worksheets[i].IsVisible = true;
            }
        }

        /// <summary>
        /// Returns a file‑system safe version of a string by removing or replacing invalid characters.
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
