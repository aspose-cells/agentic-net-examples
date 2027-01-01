using System;
using System.IO;
using Aspose.Cells;

namespace SplitPdfPerWorksheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file
            string excelPath = "input.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Input file not found: {excelPath}");
                return;
            }

            // Directory where individual PDFs will be saved
            string outputDirectory = "SplitPdfOutput";

            // Ensure the output directory exists
            if (!Directory.Exists(outputDirectory))
            {
                Directory.CreateDirectory(outputDirectory);
            }

            // Load the workbook
            Workbook sourceWorkbook;
            try
            {
                sourceWorkbook = new Workbook(excelPath);
                Console.WriteLine($"Loaded workbook: {excelPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook. Error: {ex.Message}");
                return;
            }

            // PDF save options (common for all worksheets)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Ensure each worksheet is saved as a single page PDF (optional)
                OnePagePerSheet = true
            };

            // Iterate through each worksheet and save it as a separate PDF
            for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
            {
                Worksheet sheet = sourceWorkbook.Worksheets[i];
                string sheetName = sheet.Name;

                // Create a temporary workbook that will contain only the current worksheet
                Workbook tempWorkbook = new Workbook();
                try
                {
                    // Remove the default empty sheet
                    tempWorkbook.Worksheets.Clear();

                    // Add a new empty sheet to host the copy
                    int newIndex = tempWorkbook.Worksheets.Add();
                    Worksheet newSheet = tempWorkbook.Worksheets[newIndex];

                    // Copy the source worksheet into the new sheet
                    sheet.Copy(newSheet);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to copy worksheet \"{sheetName}\". Error: {ex.Message}");
                    tempWorkbook?.Dispose();
                    continue;
                }

                // Build the output PDF file name using a custom naming convention
                string safeSheetName = MakeFileSystemSafeName(sheetName);
                string pdfFileName = Path.Combine(outputDirectory, $"{safeSheetName}_Custom.pdf");

                try
                {
                    // Save the temporary workbook as PDF using the options
                    tempWorkbook.Save(pdfFileName, pdfOptions);
                    Console.WriteLine($"Saved PDF for worksheet \"{sheetName}\" to \"{pdfFileName}\"");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF for worksheet \"{sheetName}\". Error: {ex.Message}");
                }
                finally
                {
                    // Dispose the temporary workbook to free resources
                    tempWorkbook?.Dispose();
                }
            }

            // Dispose the source workbook
            sourceWorkbook?.Dispose();

            Console.WriteLine("PDF splitting operation completed.");
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafeName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}