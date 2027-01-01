// Title: Generate a TIFF image from an Excel worksheet and send conversion results to a webhook using Aspose.Cells for .NET
// Common Searches: how to convert an Excel sheet to a TIFF file with Aspose.Cells in C# | C# code to render the first worksheet to TIFF and post the result to a webhook | Aspose.Cells ImageOrPrintOptions example for LZW compressed TIFF output | send JSON payload to an external webhook after creating a TIFF in .NET | handle errors when exporting Excel to TIFF and notifying a webhook
// Tags: Aspose.Cells worksheet to TIFF conversion | ImageOrPrintOptions TIFF LZW compression | SheetRender ToTiff method usage | C# webhook notification with HttpClient | error handling Excel to TIFF export

using System;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffWebhook
{
    // The sample loads an Excel workbook with Aspose.Cells, configures ImageOrPrintOptions for LZW‑compressed 24‑bit TIFF, renders the first worksheet to a TIFF file, verifies the file, builds a JSON result containing success status, file path, size and creation time, and posts this payload to a specified webhook URL using HttpClient, with comprehensive success and error handling.
    class Program
    {
        // Entry point – async to allow awaiting HTTP calls
        static async Task Main(string[] args)
        {
            // Expected arguments:
            // args[0] – path to the source Excel file
            // args[1] – path where the TIFF file should be saved
            // args[2] – webhook URL to notify
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsTiffWebhook <excelPath> <tiffOutputPath> <webhookUrl>");
                return;
            }

            string excelPath = args[0];
            string tiffPath = args[1];
            string webhookUrl = args[2];

            // Validate input file
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                await NotifyAsync(webhookUrl, false, $"Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // Load workbook
                var workbook = new Workbook(excelPath);

                // Configure TIFF rendering options
                var options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    // Use 24‑bit color depth for better quality; change as needed
                    TiffColorDepth = ColorDepth.Format24bpp,
                    // Optional: set resolution
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first worksheet to a single TIFF file
                var sheet = workbook.Worksheets[0];
                var renderer = new SheetRender(sheet, options);
                renderer.ToTiff(tiffPath);

                // Verify that the file was created
                if (!File.Exists(tiffPath))
                {
                    string msg = $"TIFF file was not created at '{tiffPath}'.";
                    Console.WriteLine("Error: " + msg);
                    await NotifyAsync(webhookUrl, false, msg);
                    return;
                }

                // Gather result details
                var fileInfo = new FileInfo(tiffPath);
                var result = new
                {
                    success = true,
                    filePath = tiffPath,
                    fileSizeBytes = fileInfo.Length,
                    createdUtc = fileInfo.CreationTimeUtc
                };

                Console.WriteLine($"TIFF successfully created: {tiffPath} ({fileInfo.Length} bytes)");
                await NotifyAsync(webhookUrl, true, JsonSerializer.Serialize(result));
            }
            catch (Exception ex)
            {
                // Any exception is reported as a failure
                Console.WriteLine("Exception occurred: " + ex.Message);
                await NotifyAsync(webhookUrl, false, $"Exception: {ex.Message}");
            }
        }

        /// <param name="url">The webhook endpoint.</param>
        /// <param name="isSuccess">Indicates success or failure of the conversion.</param>
        /// <param name="payload">The JSON string to send.</param>
        private static async Task NotifyAsync(string url, bool isSuccess, string payload)
        {
            using var httpClient = new HttpClient();

            // Build a minimal envelope if the caller supplied only a message
            string json;
            if (IsJson(payload))
            {
                json = payload;
            }
            else
            {
                var envelope = new
                {
                    success = isSuccess,
                    message = payload,
                    timestampUtc = DateTime.UtcNow
                };
                json = JsonSerializer.Serialize(envelope);
            }

            var content = new StringContent(json, Encoding.UTF8, "application/json");

            try
            {
                HttpResponseMessage response = await httpClient.PostAsync(url, content);
                if (response.IsSuccessStatusCode)
                {
                    Console.WriteLine($"Webhook notified successfully (HTTP {(int)response.StatusCode}).");
                }
                else
                {
                    Console.WriteLine($"Webhook notification failed (HTTP {(int)response.StatusCode}): {await response.Content.ReadAsStringAsync()}");
                }
            }
            catch (Exception httpEx)
            {
                Console.WriteLine($"Failed to send webhook: {httpEx.Message}");
            }
        }

        /// <summary>
        /// Simple check to see if a string looks like JSON.
        /// </summary>
        private static bool IsJson(string input)
        {
            input = input?.Trim();
            return (!string.IsNullOrEmpty(input) && (input.StartsWith("{") && input.EndsWith("}")));
        }
    }
}
