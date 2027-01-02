using System;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

class Program
{
    static async Task Main(string[] args)
    {
        try
        {
            // Expect the first argument to be the upload endpoint.
            // If not provided, a placeholder URL is used (replace with a real endpoint).
            string uploadUrl = args.Length > 0 ? args[0] : "https://example.com/upload";

            // ------------------------------------------------------------
            // 1. Create a workbook with sample data and a chart.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with data for the chart.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart that uses the data.
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------------------------------------
            // 2. Render the worksheet (which contains the chart) to SVG.
            // ------------------------------------------------------------
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                OnePagePerSheet = true
            };

            using (MemoryStream svgStream = new MemoryStream())
            {
                SheetRender renderer = new SheetRender(sheet, options);
                // Render the first page (the chart is on this page).
                renderer.ToImage(0, svgStream);
                svgStream.Position = 0;

                // ------------------------------------------------------------
                // 3. Compress the SVG using Deflate.
                // ------------------------------------------------------------
                byte[] compressedData;
                using (MemoryStream compressedStream = new MemoryStream())
                {
                    // DeflateStream must be disposed before we read the compressed bytes.
                    using (DeflateStream deflate = new DeflateStream(compressedStream, CompressionLevel.Optimal, leaveOpen: true))
                    {
                        svgStream.CopyTo(deflate);
                    }
                    compressedData = compressedStream.ToArray();
                }

                Console.WriteLine($"Original SVG size: {svgStream.Length} bytes");
                Console.WriteLine($"Compressed (Deflate) size: {compressedData.Length} bytes");

                // ------------------------------------------------------------
                // 4. Upload the compressed SVG to the specified endpoint.
                // ------------------------------------------------------------
                using (HttpClient client = new HttpClient())
                using (ByteArrayContent content = new ByteArrayContent(compressedData))
                {
                    // Indicate that the payload is binary and has been deflate‑compressed.
                    content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
                    content.Headers.ContentEncoding.Add("deflate");

                    HttpResponseMessage response;
                    try
                    {
                        response = await client.PostAsync(uploadUrl, content);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Upload exception: {ex.Message}");
                        return;
                    }

                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Upload succeeded.");
                    }
                    else
                    {
                        Console.WriteLine($"Upload failed. Status: {(int)response.StatusCode} {response.ReasonPhrase}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}