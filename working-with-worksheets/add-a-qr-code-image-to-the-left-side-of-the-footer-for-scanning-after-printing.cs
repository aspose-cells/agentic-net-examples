using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add some sample data (optional, just to have content in the sheet)
            worksheet.Cells["A1"].PutValue("Demo of QR code in left footer");
            worksheet.Cells["A2"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

            // Configure basic page setup (optional)
            PageSetup pageSetup = worksheet.PageSetup;
            pageSetup.Orientation = PageOrientationType.Portrait;
            pageSetup.PaperSize = PaperSizeType.PaperA4;
            pageSetup.LeftMargin = 0.5;
            pageSetup.RightMargin = 0.5;
            pageSetup.TopMargin = 0.75;
            pageSetup.BottomMargin = 0.75;

            // Load QR code image bytes from a file named "qr.png" placed next to the executable
            // Ensure the file exists; otherwise an exception will be thrown.
            string qrImagePath = "qr.png";
            if (!File.Exists(qrImagePath))
            {
                Console.WriteLine($"QR code image file \"{qrImagePath}\" not found.");
                return;
            }

            byte[] qrImageBytes = File.ReadAllBytes(qrImagePath);

            // Insert the QR code image into the left side of the footer (section 0)
            // Section indices: 0 = left, 1 = center, 2 = right
            pageSetup.SetFooterPicture(0, qrImageBytes);
            pageSetup.SetFooter(0, "&G"); // &G is the placeholder for the picture

            // Optional: add additional footer text to the center and right sections
            pageSetup.SetFooter(1, "Page &P of &N"); // center: page number
            pageSetup.SetFooter(2, "&D");           // right: current date

            // Save the workbook
            string outputPath = "QRFooterDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            Console.WriteLine("The left side of the footer now contains the QR code image.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}