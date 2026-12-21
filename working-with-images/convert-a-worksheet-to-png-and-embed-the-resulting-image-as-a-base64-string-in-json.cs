// Title: Render an Excel worksheet to a PNG image and embed it as a Base64 string in JSON using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells render worksheet as PNG and get Base64 string | How to convert an Excel sheet to PNG and include it in JSON with Aspose.Cells | Generate a Base64‑encoded PNG from an Excel workbook in .NET | Save rendered Excel worksheet image to a JSON file using Aspose.Cells | Export first worksheet to PNG and serialize to JSON in C#
// Tags: Aspose.Cells render worksheet to PNG | SheetRender ToImage base64 serialization | ImageOrPrintOptions PNG rendering Aspose.Cells | C# convert Excel sheet to Base64 image | JSON output of rendered Excel image

using System;
using System.IO;
using System.Text;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToPngBase64
{
    // The example loads an Excel workbook (or creates a sample workbook if the file is missing), uses Aspose.Cells' ImageOrPrintOptions and SheetRender to render the first worksheet as a high‑resolution PNG, converts the image bytes to a Base64 string, builds a JSON object containing the Base64 image, format, and timestamp, and writes the JSON to the console and optionally to a file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (optional command‑line argument)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Output JSON file path (optional command‑line argument)
            string outputJsonPath = args.Length > 1 ? args[1] : "output.json";

            try
            {
                // Load workbook – if the file does not exist, create a sample workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Get the first worksheet (you can change this to any worksheet you need)
                Worksheet sheet = workbook.Worksheets[0];

                // Configure rendering options for PNG output
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,          // Render the whole sheet as a single page
                    HorizontalResolution = 300,      // Optional: higher DPI for better quality
                    VerticalResolution = 300
                };

                // Render the worksheet to a memory stream
                using (MemoryStream imageStream = new MemoryStream())
                {
                    // SheetRender can render a worksheet page to a stream
                    SheetRender renderer = new SheetRender(sheet, renderOptions);
                    // Page index is zero‑based; we render the first (and only) page
                    renderer.ToImage(0, imageStream);

                    // Ensure the stream position is at the beginning before reading
                    imageStream.Position = 0;

                    // Convert the image bytes to a Base64 string
                    byte[] imageBytes = imageStream.ToArray();
                    string base64Image = Convert.ToBase64String(imageBytes);

                    // Build a simple JSON object containing the Base64 string
                    var jsonObject = new
                    {
                        imageBase64 = base64Image,
                        imageFormat = "png",
                        generatedAtUtc = DateTime.UtcNow.ToString("o")
                    };

                    // Serialize the object to JSON (indented for readability)
                    string json = JsonSerializer.Serialize(jsonObject, new JsonSerializerOptions { WriteIndented = true });

                    // Write JSON to console
                    Console.WriteLine("=== JSON Output ===");
                    Console.WriteLine(json);

                    // Optionally write JSON to a file
                    File.WriteAllText(outputJsonPath, json, Encoding.UTF8);
                    Console.WriteLine($"JSON written to \"{outputJsonPath}\"");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors – do not hide failures
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(5);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";
            ws.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

            // Calculate formulas so that totals are available in the rendered image
            wb.CalculateFormula();

            return wb;
        }
    }
}
