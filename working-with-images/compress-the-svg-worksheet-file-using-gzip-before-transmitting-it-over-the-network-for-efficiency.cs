// Title: How to GZip-compress an Aspose.Cells‑generated SVG worksheet and upload it with HttpClient in C#
// Common Searches: C# render Excel worksheet to SVG with Aspose.Cells and compress using GZipStream | send gzip‑compressed SVG from Aspose.Cells to a web API using HttpClient | Aspose.Cells export worksheet as SVG then reduce size before HTTP POST | compress SVG byte array from SheetRender in .NET for network transmission | Aspose.Cells ImageOrPrintOptions SVG output gzip compression example
// Tags: Aspose.Cells SVG export compression | C# GZipStream compress byte array | SheetRender export worksheet to SVG | HttpClient post gzip encoded SVG | ImageOrPrintOptions ImageType.Svg rendering

using System;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Needed for ImageType enum

namespace AsposeCellsSvgGzipExample
{
    // The example creates a Workbook, renders the first worksheet to SVG bytes using SheetRender with ImageType.Svg, compresses the SVG data with GZipStream, and posts the compressed payload to a specified endpoint using HttpClient. Appropriate headers (Content-Type: image/svg+xml and Content-Encoding: gzip) are set to ensure the server receives a gzip‑compressed SVG file.
    class Program
    {
        // Entry point - async to allow awaiting HttpClient calls
        static async Task Main(string[] args)
        {
            try
            {
                // 1. Create a sample workbook with some data
                Workbook workbook = CreateSampleWorkbook();

                // 2. Render the first worksheet to SVG and obtain raw bytes
                byte[] svgBytes = RenderWorksheetToSvg(workbook, 0);

                Console.WriteLine($"SVG generated. Size before compression: {svgBytes.Length} bytes.");

                // 3. Compress the SVG bytes using GZip
                byte[] compressedSvg = CompressData(svgBytes);

                Console.WriteLine($"SVG compressed. Size after compression: {compressedSvg.Length} bytes.");

                // 4. Transmit the compressed SVG over the network (POST request)
                // Replace the URL with the actual endpoint that expects a GZip-compressed SVG payload
                string uploadUrl = "https://example.com/api/uploadSvg";

                await TransmitCompressedSvgAsync(uploadUrl, compressedSvg);

                Console.WriteLine("Transmission completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleSheet";

            ws.Cells["A1"].PutValue("Aspose.Cells SVG GZip Demo");
            ws.Cells["A2"].PutValue("Date:");
            ws.Cells["B2"].PutValue(DateTime.Now);
            ws.Cells["A3"].PutValue("Value");
            ws.Cells["B3"].PutValue(12345);

            // Apply a basic style to demonstrate SVG rendering of formatting
            Style style = ws.Cells["A1"].GetStyle();
            style.Font.Size = 14;
            style.Font.IsBold = true;
            ws.Cells["A1"].SetStyle(style);

            return wb;
        }

        /// <param name="workbook">The workbook containing the worksheet.</param>
        /// <param name="worksheetIndex">Zero‑based index of the worksheet to render.</param>
        private static byte[] RenderWorksheetToSvg(Workbook workbook, int worksheetIndex)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (worksheetIndex < 0 || worksheetIndex >= workbook.Worksheets.Count)
                throw new ArgumentOutOfRangeException(nameof(worksheetIndex), "Invalid worksheet index.");

            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = ImageType.Svg, // Use Aspose.Cells.Drawing.ImageType
                OnePagePerSheet = true
                // SvgCssPrefix is obsolete; we do not set it.
            };

            SheetRender renderer = new SheetRender(workbook.Worksheets[worksheetIndex], options);

            using (MemoryStream svgStream = new MemoryStream())
            {
                // Render the first (and only) page of the sheet to the stream
                renderer.ToImage(0, svgStream);
                // Ensure the stream is positioned at the beginning for reading
                svgStream.Position = 0;
                return svgStream.ToArray();
            }
        }

        /// <summary>
        /// Compresses the supplied byte array using GZip.
        /// </summary>
        private static byte[] CompressData(byte[] data)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));

            using (MemoryStream compressedStream = new MemoryStream())
            {
                // GZipStream must be disposed to finalize the compression footer
                using (GZipStream gzip = new GZipStream(compressedStream, CompressionLevel.Optimal, leaveOpen: true))
                {
                    gzip.Write(data, 0, data.Length);
                }
                // After disposing GZipStream, the compressed data is ready
                return compressedStream.ToArray();
            }
        }

        /// <summary>
        /// Sends the compressed SVG payload to a remote HTTP endpoint using POST.
        /// </summary>
        /// <param name="url">Destination URL.</param>
        /// <param name="compressedPayload">GZip‑compressed SVG bytes.</param>
        private static async Task TransmitCompressedSvgAsync(string url, byte[] compressedPayload)
        {
            if (string.IsNullOrWhiteSpace(url)) throw new ArgumentException("URL cannot be null or empty.", nameof(url));
            if (compressedPayload == null) throw new ArgumentNullException(nameof(compressedPayload));

            using (HttpClient client = new HttpClient())
            {
                // Set appropriate headers to indicate gzip content and SVG MIME type
                HttpContent content = new ByteArrayContent(compressedPayload);
                content.Headers.ContentType = new MediaTypeHeaderValue("image/svg+xml");
                content.Headers.ContentEncoding.Add("gzip");

                HttpResponseMessage response = await client.PostAsync(url, content);
                response.EnsureSuccessStatusCode();

                // Optionally read response (e.g., confirmation message)
                string responseBody = await response.Content.ReadAsStringAsync();
                Console.WriteLine($"Server response: {responseBody}");
            }
        }
    }
}
