using System;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgCompressionDemo
{
    class Program
    {
        static async Task Main(string[] args)
        {
            const string compressedFilePath = "WorksheetSvg.gz";
            const string uploadUrl = "https://example.com/api/upload";

            try
            {
                // 1. Create a simple workbook with some data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                sheet.Cells["A1"].PutValue("Aspose.Cells SVG Compression Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue(12345);
                sheet.Cells["B2"].PutValue(3.14159);

                // 2. Render the worksheet to SVG.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg, // Aspose.Cells.Drawing.ImageType
                    OnePagePerSheet = true
                };

                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render the first page to the memory stream.
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // 3. Compress the SVG data with GZip.
                    using (FileStream fileOut = new FileStream(compressedFilePath, FileMode.Create, FileAccess.Write))
                    using (GZipStream gzip = new GZipStream(fileOut, CompressionLevel.Optimal, leaveOpen: false))
                    {
                        svgStream.CopyTo(gzip);
                    }

                    Console.WriteLine($"SVG content compressed and saved to '{compressedFilePath}' ({new FileInfo(compressedFilePath).Length} bytes).");

                    // 4. Prepare the compressed data for transmission.
                    if (!File.Exists(compressedFilePath))
                    {
                        throw new FileNotFoundException("Compressed SVG file not found.", compressedFilePath);
                    }

                    byte[] compressedBytes = await File.ReadAllBytesAsync(compressedFilePath);
                    using (HttpClient client = new HttpClient())
                    using (var content = new ByteArrayContent(compressedBytes))
                    {
                        content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
                        content.Headers.ContentEncoding.Add("gzip");
                        content.Headers.ContentLength = compressedBytes.Length;

                        Console.WriteLine($"Uploading compressed SVG to {uploadUrl} ...");
                        HttpResponseMessage response = await client.PostAsync(uploadUrl, content);
                        if (response.IsSuccessStatusCode)
                        {
                            Console.WriteLine("Upload succeeded.");
                        }
                        else
                        {
                            Console.WriteLine($"Upload failed. Status: {(int)response.StatusCode} {response.ReasonPhrase}");
                            string responseBody = await response.Content.ReadAsStringAsync();
                            Console.WriteLine("Response body: " + responseBody);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}