// Title: Insert a QR code image into the left side of an Excel worksheet footer using Aspose.Cells for .NET
// Common Searches: how to place a QR code image in the left footer of an Excel file with Aspose.Cells C# | Aspose.Cells set left footer picture programmatically in .NET | add QR code to Excel footer using Worksheet.PageSetup SetFooterPicture | C# code to embed QR code in printed Excel worksheet footer | using Aspose.Cells to add image placeholder &G to left footer
// Tags: set left footer picture with SetFooterPicture | embed QR code in Excel footer using Aspose.Cells | Excel footer image placeholder &G | add QR code to printed worksheet footer | Aspose.Cells page setup footer image

using System;
using System.IO;
using Aspose.Cells;

// The example loads a QR code image file, creates a workbook, and uses Worksheet.PageSetup.SetFooterPicture to assign the image to the left side of the footer. It inserts the &G placeholder with SetFooter, adds optional date and page‑number text to the center and right footers, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Path to the QR code image file (PNG, JPEG, BMP, etc.)
        const string qrImagePath = "qr.png";

        // Output Excel file
        const string outputPath = "QRFooterDemo.xlsx";

        try
        {
            // Verify that the QR image exists
            if (!File.Exists(qrImagePath))
            {
                Console.WriteLine($"Error: QR code image file \"{qrImagePath}\" not found.");
                return;
            }

            // Load the QR code image bytes
            byte[] qrImageBytes = File.ReadAllBytes(qrImagePath);

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Add the QR code image to the left side of the footer
            // ------------------------------------------------------------
            // Section indices for footer:
            // 0 – left, 1 – center, 2 – right
            // Set the picture for the left footer
            sheet.PageSetup.SetFooterPicture(0, qrImageBytes);

            // Insert the picture placeholder (&G) into the left footer text
            sheet.PageSetup.SetFooter(0, "&G");

            // (Optional) Add additional text to the center and right footers
            sheet.PageSetup.SetFooter(1, "Printed on &D");          // center: date
            sheet.PageSetup.SetFooter(2, "Page &P of &N");        // right: page numbers

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            Console.WriteLine("The QR code image is placed on the left side of the footer.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
