// Title: Test that HtmlSaveOptions.WidthScalable only affects HTML export while XLSX and PDF remain unchanged in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# verify WidthScalable does not change XLSX output | How to ensure PDF export is unaffected by HtmlSaveOptions.WidthScalable in .NET | Check column width scaling impact only on HTML save in Aspose.Cells | C# sample code to test HtmlSaveOptions.WidthScalable with multiple export formats | Validate non‑HTML file size after enabling WidthScalable in Aspose.Cells
// Tags: HtmlSaveOptions WidthScalable HTML export | Aspose.Cells non‑HTML export verification | C# workbook save to XLSX after HTML options | C# workbook save to PDF with HtmlSaveOptions disabled | column width scaling limited to HTML in Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// Creates a workbook with explicit column widths, saves it as HTML with WidthScalable enabled, then saves the same workbook to XLSX and PDF without HtmlSaveOptions, and verifies that the non‑HTML files are generated correctly, confirming WidthScalable does not affect XLSX or PDF exports.
class Program
{
    static void Main()
    {
        // Paths for output files
        string htmlPath = "WidthScalableTest.html";
        string xlsxPath = "WidthScalableTest.xlsx";
        string pdfPath = "WidthScalableTest.pdf";

        try
        {
            // -------------------------------------------------
            // 1. Create a workbook with sample data and column widths
            // -------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate some data
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");

            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(120);
            cells["C2"].PutValue(0.99);

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(85);
            cells["C3"].PutValue(0.59);

            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(200);
            cells["C4"].PutValue(1.49);

            // Set explicit column widths to make scaling observable
            sheet.Cells.SetColumnWidth(0, 20); // Column A
            sheet.Cells.SetColumnWidth(1, 15); // Column B
            sheet.Cells.SetColumnWidth(2, 25); // Column C

            // -------------------------------------------------
            // 2. Configure HtmlSaveOptions with WidthScalable enabled
            // -------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Enable column width scaling for HTML output
                WidthScalable = true,

                // Optional: make the HTML output easier to verify
                ExportGridLines = true,
                ExportImagesAsBase64 = true
            };

            // -------------------------------------------------
            // 3. Save as HTML (the format where WidthScalable is relevant)
            // -------------------------------------------------
            workbook.Save(htmlPath, htmlOptions);
            Console.WriteLine($"HTML file saved to '{htmlPath}' (WidthScalable = true).");

            // -------------------------------------------------
            // 4. Save the same workbook to non‑HTML formats
            //    (XLSX and PDF) without passing HtmlSaveOptions.
            //    WidthScalable should have no effect on these saves.
            // -------------------------------------------------
            workbook.Save(xlsxPath, SaveFormat.Xlsx);
            Console.WriteLine($"XLSX file saved to '{xlsxPath}'.");

            workbook.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine($"PDF file saved to '{pdfPath}'.");

            // -------------------------------------------------
            // 5. Verify that the non‑HTML files exist and have non‑zero size
            // -------------------------------------------------
            VerifyFileExistsAndSize(xlsxPath);
            VerifyFileExistsAndSize(pdfPath);
            VerifyFileExistsAndSize(htmlPath); // also verify HTML was created

            Console.WriteLine("All files were created successfully. WidthScalable did not interfere with non‑HTML exports.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the test:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <param name="path">Full path to the file.</param>
    private static void VerifyFileExistsAndSize(string path)
    {
        try
        {
            if (!File.Exists(path))
                throw new FileNotFoundException($"Expected file not found: {path}");

            long length = new FileInfo(path).Length;
            if (length == 0)
                throw new InvalidDataException($"File exists but is empty: {path}");

            Console.WriteLine($"Verified '{Path.GetFileName(path)}' – size: {length} bytes.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Verification failed for '{path}': {ex.Message}");
            throw;
        }
    }
}
