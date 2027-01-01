// Title: Render an Aspose.Cells chart to SVG, compress it with DeflateStream, and upload via HttpClient in C#
// Common Searches: C# how to compress SVG output from Aspose.Cells using DeflateStream before sending | upload deflated SVG chart with HttpClient POST in .NET | Aspose.Cells render worksheet chart to SVG and compress for network transfer | example of using DeflateStream to reduce SVG size in Aspose.Cells application | sending compressed SVG payload with content-encoding header in C#
// Tags: deflatestream compression of SVG in .NET | Aspose.Cells chart rendering to SVG | HttpClient post compressed binary payload | memory stream handling for SVG generation | content-encoding header for deflated data

using System;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Charts;               // Added for Chart and ChartType
using Aspose.Cells.Rendering;

namespace SvgCompressionUploadDemo
{
    // The sample creates a workbook with a column chart, renders the chart to SVG using Aspose.Cells, compresses the SVG bytes with a DeflateStream at optimal level, and posts the compressed payload to a specified URL via HttpClient, setting the appropriate content‑type and content‑encoding headers.
    class Program
    {
        // Entry point – async to allow awaiting HttpClient calls
        static async Task Main(string[] args)
        {
            // Validate input arguments (expects a target upload URL)
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: SvgCompressionUploadDemo <upload_url>");
                return;
            }

            string uploadUrl = args[0];

            try
            {
                // 1️⃣ Create a workbook with sample data and a chart
                Workbook workbook = CreateSampleWorkbook();

                // 2️⃣ Render the first worksheet chart to SVG in memory
                byte[] svgBytes = RenderChartToSvg(workbook);

                // 3️⃣ Compress the SVG using Deflate (raw DEFLATE stream)
                byte[] compressedSvg = DeflateCompress(svgBytes);

                // 4️⃣ Upload the compressed payload
                await UploadCompressedSvgAsync(uploadUrl, compressedSvg);

                Console.WriteLine("SVG chart compressed and uploaded successfully.");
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

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("B");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            return wb;
        }

        private static byte[] RenderChartToSvg(Workbook workbook)
        {
            // Configure SVG rendering options
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                OnePagePerSheet = true,
                // Optional: make the SVG fit the viewport (obsolete but still functional)
                SVGFitToViewPort = true
            };

            // Render the worksheet to a memory stream
            using (MemoryStream svgStream = new MemoryStream())
            {
                SheetRender renderer = new SheetRender(workbook.Worksheets[0], options);
                renderer.ToImage(0, svgStream);
                svgStream.Position = 0;

                // Return the raw SVG bytes
                return svgStream.ToArray();
            }
        }

        /// <summary>
        /// Compresses the supplied byte array using the Deflate algorithm (no wrapper).
        /// </summary>
        private static byte[] DeflateCompress(byte[] data)
        {
            using (MemoryStream output = new MemoryStream())
            {
                // Use DeflateStream with optimal compression level
                using (DeflateStream deflate = new DeflateStream(output, CompressionLevel.Optimal, leaveOpen: true))
                {
                    deflate.Write(data, 0, data.Length);
                }

                // Reset position to read the compressed data
                output.Position = 0;
                return output.ToArray();
            }
        }

        /// <summary>
        /// Sends the compressed SVG payload to the specified URL via HTTP POST.
        /// </summary>
        private static async Task UploadCompressedSvgAsync(string url, byte[] compressedData)
        {
            using (HttpClient client = new HttpClient())
            {
                // Prepare the content – raw binary with appropriate headers
                using (ByteArrayContent content = new ByteArrayContent(compressedData))
                {
                    content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
                    content.Headers.ContentEncoding.Add("deflate"); // Inform server of compression

                    HttpResponseMessage response = await client.PostAsync(url, content);
                    response.EnsureSuccessStatusCode();
                }
            }
        }
    }
}
