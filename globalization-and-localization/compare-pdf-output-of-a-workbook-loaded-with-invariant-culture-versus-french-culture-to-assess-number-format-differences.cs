// Title: Generate PDFs from an Excel workbook using InvariantCulture and French (fr-FR) settings with Aspose.Cells for .NET and compare the outputs
// Common Searches: how to set workbook culture to fr-FR before saving as PDF with Aspose.Cells C# | export Excel to PDF with invariant culture using Aspose.Cells .NET | compare number formatting differences in PDFs generated from Excel under different CultureInfo | Aspose.Cells PDFSaveOptions example for locale‑specific number formats | detect locale differences in PDF output from an Aspose.Cells workbook
// Tags: Aspose.Cells set workbook CultureInfo | PDF export culture-specific number format | C# compare PDF files bytewise | custom numeric format localization Aspose.Cells | fr-FR locale PDF generation Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ComparePdfCulture
{
    // The sample creates or loads an Excel workbook, applies a custom numeric format, clones the workbook twice, sets Settings.CultureInfo to InvariantCulture for one clone and to French (fr-FR) for the other, saves each clone as a PDF using PdfSaveOptions, and then compares the two PDFs byte‑by‑byte to reveal any culture‑dependent number‑format differences in the generated PDFs.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputExcelPath = "sample.xlsx";          // source workbook (will be created if missing)
            string invariantPdfPath = "InvariantCulture.pdf";
            string frenchPdfPath = "FrenchCulture.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a sample workbook (or load an existing one)
                // ------------------------------------------------------------
                Workbook baseWorkbook;
                if (File.Exists(inputExcelPath))
                {
                    baseWorkbook = new Workbook(inputExcelPath);
                }
                else
                {
                    // Create a simple workbook with numbers that show culture differences
                    baseWorkbook = new Workbook();
                    Worksheet ws = baseWorkbook.Worksheets[0];
                    ws.Name = "Data";

                    // Put a numeric value
                    Cell numCell = ws.Cells["A1"];
                    numCell.PutValue(1234567.89);

                    // Apply a custom number format that uses group and decimal separators
                    Style style = baseWorkbook.CreateStyle();
                    style.Custom = "#,##0.00"; // will be interpreted according to CultureInfo
                    numCell.SetStyle(style);

                    // Save the sample workbook for reference (optional)
                    baseWorkbook.Save(inputExcelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputExcelPath)}'.");
                }

                // ------------------------------------------------------------
                // 2. Save PDF with InvariantCulture
                // ------------------------------------------------------------
                Workbook invariantWb = new Workbook();
                invariantWb.Copy(baseWorkbook);
                invariantWb.Settings.CultureInfo = CultureInfo.InvariantCulture;

                // Verify the formatted string under invariant culture
                string invariantFormatted = invariantWb.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Invariant culture formatted value: {invariantFormatted}");

                // Save to PDF
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each sheet is on a separate page (optional)
                    OnePagePerSheet = true
                };
                invariantWb.Save(invariantPdfPath, pdfOptions);
                Console.WriteLine($"Invariant‑culture PDF saved to '{Path.GetFullPath(invariantPdfPath)}'.");

                // ------------------------------------------------------------
                // 3. Save PDF with French culture (fr-FR)
                // ------------------------------------------------------------
                Workbook frenchWb = new Workbook();
                frenchWb.Copy(baseWorkbook);
                frenchWb.Settings.CultureInfo = new CultureInfo("fr-FR");

                // Verify the formatted string under French culture
                string frenchFormatted = frenchWb.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"French culture formatted value: {frenchFormatted}");

                // Save to PDF
                frenchWb.Save(frenchPdfPath, pdfOptions);
                Console.WriteLine($"French‑culture PDF saved to '{Path.GetFullPath(frenchPdfPath)}'.");

                // ------------------------------------------------------------
                // 4. Compare the two PDF files byte‑by‑byte
                // ------------------------------------------------------------
                bool pdfsAreIdentical = CompareFiles(invariantPdfPath, frenchPdfPath);
                if (pdfsAreIdentical)
                {
                    Console.WriteLine("The PDF files are identical – no culture‑specific formatting differences detected.");
                }
                else
                {
                    Console.WriteLine("The PDF files differ – number formatting is culture‑dependent.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        static bool CompareFiles(string filePath1, string filePath2)
        {
            if (!File.Exists(filePath1))
                throw new FileNotFoundException($"File not found: {filePath1}");
            if (!File.Exists(filePath2))
                throw new FileNotFoundException($"File not found: {filePath2}");

            byte[] bytes1 = File.ReadAllBytes(filePath1);
            byte[] bytes2 = File.ReadAllBytes(filePath2);

            if (bytes1.Length != bytes2.Length)
                return false;

            for (int i = 0; i < bytes1.Length; i++)
            {
                if (bytes1[i] != bytes2[i])
                    return false;
            }

            return true;
        }
    }
}
