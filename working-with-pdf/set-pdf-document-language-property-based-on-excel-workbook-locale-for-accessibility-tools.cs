using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfLanguageDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// The program loads an Excel workbook, determines the appropriate language code,
        /// and saves the workbook as a PDF. Note: Aspose.Cells PdfSaveOptions does not expose
        /// a direct Language property; the language information can be stored in the workbook
        /// properties and will be carried over when supported.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define input and output file paths.
            //    Adjust these paths as needed for your environment.
            // -----------------------------------------------------------------
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // -----------------------------------------------------------------
            // 2. Verify that the input file exists to avoid FileNotFoundException.
            // -----------------------------------------------------------------
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Input file \"{inputExcelPath}\" not found.");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Load the workbook.
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Workbook loaded successfully from \"{inputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Determine the language code to embed in the PDF.
            //    Preference order:
            //      a) Built‑in document property "Language" (if set).
            //      b) CultureInfo of the current thread (e.g., "en-US").
            // -----------------------------------------------------------------
            string languageCode = GetWorkbookLanguage(workbook);
            Console.WriteLine($"Using language code \"{languageCode}\" for PDF document.");

            // -----------------------------------------------------------------
            // 5. Configure PDF save options.
            //    The Language property is not available in PdfSaveOptions; however,
            //    you can store the language in the workbook's built‑in properties,
            //    which some PDF readers may use.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: set compliance to PDF/A for better accessibility.
                Compliance = PdfCompliance.PdfA1b,

                // Optional: one page per worksheet (adjust as needed).
                OnePagePerSheet = true
            };

            // Store the language in the workbook's built‑in property before saving.
            try
            {
                workbook.BuiltInDocumentProperties.Language = languageCode;
            }
            catch
            {
                // Ignored if the property is unavailable.
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook as a PDF using the configured options.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
            }
        }

        /// <summary>
        /// Retrieves the language code for the workbook.
        /// </summary>
        /// <param name="workbook">The loaded workbook.</param>
        /// <returns>A language code string (e.g., "en-US").</returns>
        private static string GetWorkbookLanguage(Workbook workbook)
        {
            // Attempt to read the built‑in document property "Language".
            // If it is empty or null, fall back to the current culture.
            try
            {
                string builtInLang = workbook.BuiltInDocumentProperties.Language;
                if (!string.IsNullOrWhiteSpace(builtInLang))
                {
                    return builtInLang;
                }
            }
            catch
            {
                // Ignored – property may not be available in older versions.
            }

            // Fallback to the thread's current culture.
            return CultureInfo.CurrentCulture.Name; // e.g., "en-US"
        }
    }
}