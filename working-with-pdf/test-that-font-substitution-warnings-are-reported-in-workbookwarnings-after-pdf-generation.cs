using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FontSubstitutionWarningDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated PDF
            const string pdfPath = "FontSubstitutionDemo.pdf";

            // List to collect warnings
            var warningCollector = new WarningCollector();

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and add a cell with a non‑existent font
                // ------------------------------------------------------------
                using (Workbook workbook = new Workbook())
                {
                    // Register the warning callback to capture warnings
                    workbook.Settings.WarningCallback = warningCollector;

                    Worksheet sheet = workbook.Worksheets[0];

                    // Put some text into A1
                    sheet.Cells["A1"].PutValue("This text uses a missing font");

                    // Create a style that references a font that does not exist on the system
                    Style missingFontStyle = workbook.CreateStyle();
                    missingFontStyle.Font.Name = "NonExistentFont12345"; // deliberately bogus
                    sheet.Cells["A1"].SetStyle(missingFontStyle);

                    // ------------------------------------------------------------
                    // 2. Save the workbook as PDF – this should trigger a font‑substitution warning
                    // ------------------------------------------------------------
                    PdfSaveOptions pdfOptions = new PdfSaveOptions();
                    workbook.Save(pdfPath, pdfOptions);
                    
                    // ------------------------------------------------------------
                    // 3. Examine collected warnings for FontSubstitution warnings
                    // ------------------------------------------------------------
                    bool fontSubstitutionWarningFound = false;

                    foreach (WarningInfo warning in warningCollector.Warnings)
                    {
                        // Use the updated Type property (ExceptionType) to identify font substitution
                        if (warning.Type == ExceptionType.FontSubstitution)
                        {
                            fontSubstitutionWarningFound = true;
                            Console.WriteLine("=== Font Substitution Warning Detected ===");
                            Console.WriteLine($"Description : {warning.Description}");
                            Console.WriteLine($"Corrected   : {warning.CorrectedObject}");
                            Console.WriteLine($"ErrorObject : {warning.ErrorObject}");
                            Console.WriteLine("-------------------------------------------");
                        }
                    }

                    if (!fontSubstitutionWarningFound)
                    {
                        Console.WriteLine("No Font Substitution warnings were reported after PDF generation.");
                    }
                    else
                    {
                        Console.WriteLine("Font Substitution warning(s) successfully captured.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            finally
            {
                // ------------------------------------------------------------
                // 4. Clean up
                // ------------------------------------------------------------
                Console.WriteLine("Demo completed. Press any key to exit.");
                Console.ReadKey();
            }
        }

        // Simple warning collector implementing IWarningCallback
        private class WarningCollector : IWarningCallback
        {
            public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

            public void Warning(WarningInfo warningInfo)
            {
                // Store each warning for later inspection
                Warnings.Add(warningInfo);
            }
        }
    }
}