// Title: Generate a multi‑page TIFF from an Excel workbook and send conversion status to a webhook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert Excel to multi‑page TIFF and post result to webhook | how to render a workbook as TIFF with LZW compression and notify an external service in .NET | send JSON payload with conversion status after creating TIFF from .xlsx using Aspose.Cells | Aspose.Cells TIFF export with HttpClient webhook notification example | C# code to convert .xlsx to TIFF and call a REST webhook on success
// Tags: Aspose.Cells workbook to TIFF conversion | C# TIFF rendering with ImageOrPrintOptions | LZW compression TIFF export Aspose.Cells | HttpClient JSON webhook notification | error handling workbook to image Aspose.Cells

using System;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffWebhook
{
    // Simple DTO for webhook payload
    // The sample loads an Excel workbook, renders it to a multi‑page TIFF using Aspose.Cells with LZW compression and 300 dpi resolution, verifies the output file, builds a JSON payload indicating success or failure, and posts this payload to a specified webhook URL via HttpClient regardless of the conversion outcome.
    public class ConversionResult
    {
        public string Status { get; set; } = "failure";
        public string? OutputFile { get; set; }
        public string? Message { get; set; }
        public string Timestamp { get; set; } = DateTime.UtcNow.ToString("o");
    }

    class Program
    {
        // Entry point
        static async Task Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.tiff";
            const string webhookUrl = "https://example.com/webhook";

            var result = new ConversionResult();

            try
            {
                // Verify input file exists
                if (!File.Exists(inputFile))
                    throw new FileNotFoundException($"Input file not found: {inputFile}");

                // Load workbook
                using var workbook = new Workbook(inputFile);

                // Configure TIFF rendering options
                var options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the workbook to a TIFF file
                var renderer = new WorkbookRender(workbook, options);
                try
                {
                    renderer.ToImage(outputFile);
                }
                finally
                {
                    // Ensure resources are released
                    renderer.Dispose();
                }

                // Verify that the TIFF file was created
                if (!File.Exists(outputFile))
                    throw new IOException($"Failed to create TIFF file: {outputFile}");

                // Populate success payload
                result.Status = "success";
                result.OutputFile = Path.GetFullPath(outputFile);
                result.Message = "TIFF conversion completed successfully.";
                result.Timestamp = DateTime.UtcNow.ToString("o");

                Console.WriteLine($"TIFF image saved to: {outputFile}");
            }
            catch (Exception ex)
            {
                // Populate failure payload
                result.Status = "failure";
                result.OutputFile = null;
                result.Message = ex.Message;
                result.Timestamp = DateTime.UtcNow.ToString("o");

                Console.Error.WriteLine($"Error: {ex.Message}");
            }
            finally
            {
                // Notify external webhook regardless of success or failure
                await NotifyWebhookAsync(webhookUrl, result);
            }
        }

        // Sends a JSON payload to the specified webhook URL via HTTP POST
        private static async Task NotifyWebhookAsync(string url, ConversionResult payload)
        {
            try
            {
                using var httpClient = new HttpClient();

                string json = JsonSerializer.Serialize(payload);
                using var content = new StringContent(json, Encoding.UTF8, "application/json");

                // Optional: set a custom User-Agent header
                httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("AsposeCellsTiffWebhook/1.0");

                HttpResponseMessage response = await httpClient.PostAsync(url, content);
                string responseBody = await response.Content.ReadAsStringAsync();

                if (response.IsSuccessStatusCode)
                {
                    Console.WriteLine($"Webhook notified successfully. Response: {responseBody}");
                }
                else
                {
                    Console.Error.WriteLine($"Webhook notification failed. Status: {(int)response.StatusCode} - {response.ReasonPhrase}");
                    Console.Error.WriteLine($"Response body: {responseBody}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception while notifying webhook: {ex.Message}");
            }
        }
    }
}
