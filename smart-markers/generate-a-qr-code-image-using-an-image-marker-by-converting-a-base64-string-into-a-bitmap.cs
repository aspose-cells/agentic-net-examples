// Title: Create a QR code image marker from a Base64 string and insert it into an Excel worksheet using Aspose.Cells for .NET
// Common Searches: how to use Aspose.Cells WorkbookDesigner to bind a Base64 image to a smart marker in C# | convert a Base64 encoded PNG to a bitmap and embed it as an image marker in an Excel file with Aspose.Cells | C# example for inserting a QR code stored as Base64 into an Excel worksheet using smart markers | Aspose.Cells set image data source from byte array for QR code marker | generate placeholder QR code PNG bytes and embed via image marker in Aspose.Cells
// Tags: Aspose.Cells WorkbookDesigner SetDataSource image bytes | embed Base64 PNG as image marker Aspose.Cells | C# convert Base64 to bitmap for Excel smart marker | QR code image marker Aspose.Cells | generate placeholder QR code PNG bytes C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsQrCodeExample
{
    // The sample generates a minimal PNG representing a QR code, encodes it to a Base64 string, decodes it back to a byte array, places an image marker (&=$QRImage) in cell A1, binds the byte array to the marker with WorkbookDesigner, processes the smart markers, and saves the workbook as QRCodeWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string qrContent = "https://example.com";

                // Generate placeholder QR code PNG bytes (1x1 black pixel)
                byte[] qrBytes = GeneratePlaceholderQrCodeBytes();

                // Convert to Base64 string
                string base64Qr = Convert.ToBase64String(qrBytes);
                Console.WriteLine("Base64 QR Code string generated (first 100 chars):");
                Console.WriteLine(base64Qr.Substring(0, Math.Min(100, base64Qr.Length)) + "...");

                // Decode Base64 back to byte array
                byte[] decodedBytes = Convert.FromBase64String(base64Qr);
                Console.WriteLine("Image bytes successfully reconstructed from Base64.");

                // Create a workbook and place an image marker
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "QRSheet";
                sheet.Cells["A1"].PutValue("&=$QRImage");

                // Bind the image bytes to the marker using WorkbookDesigner
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("QRImage", decodedBytes);
                designer.Process();

                // Save the workbook
                const string outputPath = "QRCodeWorkbook.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Returns a minimal PNG byte array (1x1 black pixel) as a placeholder QR code.
        private static byte[] GeneratePlaceholderQrCodeBytes()
        {
            return new byte[]
            {
                0x89,0x50,0x4E,0x47,0x0D,0x0A,0x1A,0x0A,
                0x00,0x00,0x00,0x0D,0x49,0x48,0x44,0x52,
                0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x01,
                0x08,0x02,0x00,0x00,0x00,0x90,0x77,0x53,
                0xDE,0x00,0x00,0x00,0x0A,0x49,0x44,0x41,
                0x54,0x08,0xD7,0x63,0xF8,0xCF,0xC0,0x00,
                0x00,0x04,0x00,0x01,0xE2,0x26,0x05,0x9B,
                0x00,0x00,0x00,0x00,0x49,0x45,0x4E,0x44,
                0xAE,0x42,0x60,0x82
            };
        }
    }
}
