using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FontSubstitutionWarningDemo
{
    // Custom warning callback that captures font substitution warnings
    public class FontWarningHandler : IWarningCallback
    {
        // Store all captured warnings
        public List<WarningInfo> CapturedWarnings { get; } = new List<WarningInfo>();

        public void Warning(WarningInfo warningInfo)
        {
            // Only interested in font substitution warnings
            if (warningInfo.WarningType == WarningType.FontSubstitution)
            {
                CapturedWarnings.Add(warningInfo);
                Console.WriteLine($"[Font Substitution] {warningInfo.Description}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (you can replace this with your own file)
            const string inputPath = "sample.xlsx";
            // Path to the generated PDF file
            const string outputPath = "sample.pdf";

            // Ensure we have a workbook to work with
            Workbook workbook;
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a simple workbook with a cell that uses a non‑existent font
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Put some text
                Cell cell = sheet.Cells["A1"];
                cell.PutValue("This text uses a missing font");

                // Apply a style with a font that does not exist on the system
                Style style = workbook.CreateStyle();
                style.Font.Name = "NonExistentFont12345";
                cell.SetStyle(style);

                // Save the temporary Excel file for reference (optional)
                workbook.Save(inputPath);
                Console.WriteLine($"Created temporary workbook '{inputPath}'.");
            }

            // Prepare PDF save options and attach the warning callback
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // You can set any PDF options you need here (e.g., compliance, one page per sheet, etc.)
                OnePagePerSheet = true,
                // Attach the custom warning handler
                WarningCallback = new FontWarningHandler()
            };

            // Perform the conversion to PDF
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF conversion: {ex.Message}");
                return;
            }

            // Retrieve and log the captured font substitution warnings
            if (pdfOptions.WarningCallback is FontWarningHandler handler && handler.CapturedWarnings.Count > 0)
            {
                Console.WriteLine("\n=== Font Substitution Warnings ===");
                foreach (var warning in handler.CapturedWarnings)
                {
                    Console.WriteLine($"- Description : {warning.Description}");
                    Console.WriteLine($"  Corrected   : {warning.CorrectedObject}");
                    Console.WriteLine($"  ErrorObject : {warning.ErrorObject}");
                    Console.WriteLine();
                }
            }
            else
            {
                Console.WriteLine("\nNo font substitution warnings were reported.");
            }
        }
    }
}