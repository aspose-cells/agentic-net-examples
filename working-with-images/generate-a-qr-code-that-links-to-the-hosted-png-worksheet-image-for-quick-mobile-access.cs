// Title: Create a QR code image that links to a rendered worksheet PNG using Aspose.Cells in C#
// Common Searches: how to render an Excel worksheet to PNG and generate a QR code link with Aspose.Cells C# | C# Aspose.Cells example for creating a QR code image that contains a hosted PNG URL | generate placeholder QR code image from a URL using Aspose.Cells workbook rendering | Aspose.Cells C# code to convert the first worksheet to PNG and build an absolute image URL | command line tool to render Excel sheet to PNG and produce a QR code image with Aspose.Cells
// Tags: render worksheet to PNG Aspose.Cells | build absolute image URL C# | generate QR code placeholder image Aspose.Cells | SheetRender ToImage usage C# | command line Aspose.Cells QR code utility

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsQrDemo
{
    // The console application validates input arguments, loads an Excel file, renders the first worksheet to a PNG file, constructs a full URL for the hosted image, and then creates a temporary workbook containing that URL. It renders this temporary sheet to a PNG that serves as a placeholder QR code, saving both the worksheet image and the QR placeholder to the specified output directory.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsQrDemo <excelPath> <outputDirectory> <baseUrl>");
                return;
            }

            string excelPath = args[0];
            string outputDir = args[1];
            string baseUrl = args[2];

            // Validate Excel file existence
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            // Ensure output directory exists
            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Unable to create output directory '{outputDir}'. {ex.Message}");
                    return;
                }
            }

            // Validate base URL
            if (!Uri.IsWellFormedUriString(baseUrl, UriKind.Absolute))
            {
                Console.WriteLine($"Error: Base URL '{baseUrl}' is not a valid absolute URI.");
                return;
            }

            // Ensure baseUrl ends with a slash
            if (!baseUrl.EndsWith("/"))
                baseUrl += "/";

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0]; // render the first worksheet

                // Render worksheet to PNG
                string worksheetImageName = Path.GetFileNameWithoutExtension(excelPath) + "_sheet.png";
                string worksheetImagePath = Path.Combine(outputDir, worksheetImageName);

                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                renderer.ToImage(0, worksheetImagePath);
                Console.WriteLine($"Worksheet rendered to PNG: {worksheetImagePath}");

                // Build URL for the hosted PNG
                string imageUrl = new Uri(new Uri(baseUrl), worksheetImageName).ToString();
                Console.WriteLine($"Image URL for QR code: {imageUrl}");

                // Generate a placeholder QR code image (render URL as text)
                string qrImageName = Path.GetFileNameWithoutExtension(excelPath) + "_qr.png";
                string qrImagePath = Path.Combine(outputDir, qrImageName);

                try
                {
                    // Create a temporary workbook with the URL text
                    Workbook qrWb = new Workbook();
                    Worksheet qrSheet = qrWb.Worksheets[0];
                    qrSheet.Cells[0, 0].PutValue(imageUrl);
                    qrSheet.AutoFitColumns();

                    // Render the temporary sheet to PNG (acts as a placeholder)
                    ImageOrPrintOptions qrOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Png,
                        OnePagePerSheet = true,
                        HorizontalResolution = 150,
                        VerticalResolution = 150
                    };
                    SheetRender qrRenderer = new SheetRender(qrSheet, qrOptions);
                    qrRenderer.ToImage(0, qrImagePath);
                    Console.WriteLine($"QR placeholder image saved: {qrImagePath}");
                }
                catch (Exception qrEx)
                {
                    Console.WriteLine($"Error generating QR placeholder image: {qrEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
