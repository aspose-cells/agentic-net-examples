// Title: How to verify font substitution warnings after exporting an Excel workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells capture font substitution warnings during PDF conversion | retrieve warning messages after saving workbook as PDF with Aspose.Cells | use IWarningCallback to detect missing fonts in PDF export Aspose.Cells | check workbook.Warnings for FontSubstitution after PDF generation in .NET | log font substitution warnings when converting Excel to PDF with Aspose.Cells
// Tags: font substitution warning Aspose.Cells | PDF export warning callback C# | IWarningCallback implementation Aspose.Cells | nonexistent font handling PDF conversion | collect workbook warnings after SaveFormat.Pdf

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FontSubstitutionWarningTest
{
    // Creates a workbook, applies a style with a non‑existent font, registers a WarningCollector via workbook.Settings.WarningCallback, saves the workbook as PDF, then iterates the collected WarningInfo objects to count and display any FontSubstitution warnings.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated PDF
            string pdfPath = "FontSubstitutionTest.pdf";

            // Ensure any previous file is removed
            try
            {
                if (File.Exists(pdfPath))
                    File.Delete(pdfPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to delete existing PDF: {ex.Message}");
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Put some text into a cell
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("This text uses a non‑existent font.");

            // Create a style that references a font that does not exist on the system
            Style style = workbook.CreateStyle();
            style.Font.Name = "NonExistentFont12345"; // deliberately invalid font name
            style.Font.Size = 14;
            style.Font.IsBold = true;

            // Apply the style to the cell
            StyleFlag flag = new StyleFlag { All = true };
            cell.SetStyle(style, flag);

            // Set up a warning collector
            var warningCollector = new WarningCollector();
            workbook.Settings.WarningCallback = warningCollector;

            // Save the workbook as PDF
            try
            {
                workbook.Save(pdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF saved to '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during PDF generation: " + ex.Message);
                return;
            }

            // After saving, inspect collected warnings
            int fontSubstitutionCount = 0;
            foreach (WarningInfo warning in warningCollector.Warnings)
            {
                // Use the updated Type property (ExceptionType) instead of the obsolete WarningType
                if (warning.Type == ExceptionType.FontSubstitution)
                {
                    fontSubstitutionCount++;
                    Console.WriteLine("Font substitution warning detected:");
                    Console.WriteLine($"  Description : {warning.Description}");
                    Console.WriteLine($"  Corrected   : {warning.CorrectedObject}");
                }
            }

            if (fontSubstitutionCount == 0)
                Console.WriteLine("No font substitution warnings were reported.");
            else
                Console.WriteLine($"Total font substitution warnings: {fontSubstitutionCount}");

            // Optional: clean up the generated PDF (comment out if you want to keep the file)
            // try { File.Delete(pdfPath); } catch { }
        }
    }

    // Simple warning collector implementing IWarningCallback
    class WarningCollector : IWarningCallback
    {
        public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

        public void Warning(WarningInfo warningInfo)
        {
            // Store all warnings for later inspection
            Warnings.Add(warningInfo);
        }
    }
}
