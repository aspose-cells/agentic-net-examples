using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;
using System.Drawing;
using System.Drawing.Imaging;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the source Excel workbook (e.g., "input.xlsx")
        // 1 - Output directory where PNG will be saved
        // 2 - Public URL that will point to the generated PNG (e.g., "https://myserver.com/files/worksheet.png")
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <excelPath> <outputFolder> <pngPublicUrl>");
            return;
        }

        string excelPath = args[0];
        string outputFolder = args[1];
        string pngPublicUrl = args[2];

        try
        {
            // Validate input file
            if (!File.Exists(excelPath))
                throw new FileNotFoundException($"Excel file not found: {excelPath}");

            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Load the workbook
            Workbook workbook = new Workbook(excelPath);
            Worksheet worksheet = workbook.Worksheets[0]; // Render the first worksheet

            // Configure image rendering options
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,
                HorizontalResolution = 96,
                VerticalResolution = 96
            };

            // Render the worksheet to a PNG file
            SheetRender sheetRender = new SheetRender(worksheet, imgOptions);
            string pngFilePath = Path.Combine(outputFolder, "worksheet.png");
            sheetRender.ToImage(0, pngFilePath);
            Console.WriteLine($"Worksheet rendered to PNG: {pngFilePath}");

            // NOTE: QR code generation requires the QRCoder NuGet package.
            // Uncomment the block below after adding the package reference.

            /*
            using (var qrGenerator = new QRCoder.QRCodeGenerator())
            {
                var qrData = qrGenerator.CreateQrCode(pngPublicUrl, QRCoder.QRCodeGenerator.ECCLevel.Q);
                using (var qrCode = new QRCoder.QRCode(qrData))
                {
                    using (Bitmap qrBitmap = qrCode.GetGraphic(20))
                    {
                        string qrFilePath = Path.Combine(outputFolder, "worksheet_qr.png");
                        qrBitmap.Save(qrFilePath, ImageFormat.Png);
                        Console.WriteLine($"QR code saved to: {qrFilePath}");
                    }
                }
            }
            */
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}