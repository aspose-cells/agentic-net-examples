// Title: Verify that an ODS page background image appears in a PDF exported with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells verify ODS background image in generated PDF | how to check if ODS page background graphic is rendered in PDF using Aspose.Cells | Aspose.Cells .NET confirm embedded background picture after ODS to PDF conversion | sample code to validate PDF contains ODS background image with Aspose.Cells | detect embedded PNG from ODS workbook in exported PDF using C#
// Tags: Aspose.Cells ODS page background image | PDF export background verification Aspose.Cells | C# ODS to PDF conversion with graphic | embed ODS background graphic Aspose.Cells | validate PDF contains embedded image Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

// The example creates a placeholder PNG if needed, loads its bytes, assigns them to the ODS page background via the OdsPageBackground API, saves the workbook as ODS, exports it to PDF, and then reads the PDF bytes to locate the original image byte sequence, confirming that the background graphic is present in the exported PDF.
class Program
{
    static void Main()
    {
        // Paths for the resources and output files
        string imagePath = "background.png";
        string odsPath = "workbook_with_background.ods";
        string pdfPath = "exported_with_background.pdf";

        try
        {
            // ------------------------------------------------------------
            // 1. Ensure a background image exists (create a simple one if needed)
            // ------------------------------------------------------------
            if (!File.Exists(imagePath))
            {
                // A 1x1 pixel PNG (transparent) encoded in base64
                const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK2cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(base64Png);
                File.WriteAllBytes(imagePath, pngBytes);
                Console.WriteLine($"Created placeholder background image: {imagePath}");
            }

            // Load the image bytes – this will be embedded as the ODS page background
            byte[] imageBytes = File.ReadAllBytes(imagePath);

            // ------------------------------------------------------------
            // 2. Create a workbook and configure ODS page background graphic
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add some sample data so the PDF is not empty
            sheet.Cells["A1"].PutValue("Sample Data");
            sheet.Cells["A2"].PutValue(123);
            sheet.Cells["B1"].PutValue(DateTime.Now);

            // Access the ODS page background through PageSetup
            PageSetup pageSetup = sheet.PageSetup;
            OdsPageBackground odsBackground = pageSetup.ODSPageBackground;

            // Configure the background as a graphic
            odsBackground.Type = OdsPageBackgroundType.Graphic;
            odsBackground.GraphicData = imageBytes;                     // embed the image bytes
            odsBackground.GraphicType = OdsPageBackgroundGraphicType.Area; // draw the image as an area (full page)
            odsBackground.GraphicPositionType = OdsPageBackgroundGraphicPositionType.CenterCenter;

            // ------------------------------------------------------------
            // 3. Save the workbook as ODS (optional – useful for manual inspection)
            // ------------------------------------------------------------
            workbook.Save(odsPath, SaveFormat.Ods);
            Console.WriteLine($"Workbook saved as ODS: {odsPath}");

            // ------------------------------------------------------------
            // 4. Export the workbook to PDF
            // ------------------------------------------------------------
            workbook.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine($"Workbook exported to PDF: {pdfPath}");

            // ------------------------------------------------------------
            // 5. Verify that the background graphic is present in the PDF
            // ------------------------------------------------------------
            bool graphicFound = VerifyGraphicInPdf(pdfPath, imageBytes);
            Console.WriteLine(graphicFound
                ? "Verification succeeded: background graphic is present in the PDF."
                : "Verification failed: background graphic was NOT found in the PDF.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <param name="pdfFilePath">Path to the PDF file.</param>
    /// <param name="originalImageBytes">Original image bytes that were embedded.</param>
    /// <returns>True if a matching image byte sequence is found; otherwise false.</returns>
    private static bool VerifyGraphicInPdf(string pdfFilePath, byte[] originalImageBytes)
    {
        try
        {
            if (!File.Exists(pdfFilePath))
            {
                Console.WriteLine("PDF file not found for verification.");
                return false;
            }

            // Read the entire PDF file into memory
            byte[] pdfBytes = File.ReadAllBytes(pdfFilePath);

            // Look for the image byte pattern inside the PDF bytes
            return ContainsSubArray(pdfBytes, originalImageBytes);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Verification error: {ex.Message}");
            return false;
        }
    }

    private static bool AreByteArraysEqual(byte[] a, byte[] b)
    {
        if (a == null || b == null) return false;
        if (a.Length != b.Length) return false;
        for (int i = 0; i < a.Length; i++)
        {
            if (a[i] != b[i]) return false;
        }
        return true;
    }

    private static bool ContainsSubArray(byte[] larger, byte[] smaller)
    {
        if (smaller == null || larger == null) return false;
        if (smaller.Length == 0) return true;
        if (larger.Length < smaller.Length) return false;

        for (int i = 0; i <= larger.Length - smaller.Length; i++)
        {
            bool match = true;
            for (int j = 0; j < smaller.Length; j++)
            {
                if (larger[i + j] != smaller[j])
                {
                    match = false;
                    break;
                }
            }
            if (match) return true;
        }
        return false;
    }
}
