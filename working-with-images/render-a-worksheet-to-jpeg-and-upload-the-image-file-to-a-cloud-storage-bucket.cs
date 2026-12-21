// Title: Convert an Excel worksheet to a 300 dpi JPEG image and upload it to a cloud storage bucket using Aspose.Cells for .NET
// Common Searches: how to export an Excel worksheet as a JPEG image with Aspose.Cells in C# | c# render first worksheet to high resolution JPEG using Aspose.Cells SheetRender | upload generated JPEG file to AWS S3 from a .NET console application | set OnePagePerSheet option to capture full worksheet in a single image | delete temporary JPEG file after uploading to cloud storage in C#
// Tags: Aspose.Cells SheetRender JPEG export | C# render worksheet to high‑resolution image | upload file to cloud storage bucket from .NET | OnePagePerSheet full sheet image option | temporary file cleanup after image generation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorksheetToJpegAndUpload
{
    // The example loads an Excel workbook, uses Aspose.Cells SheetRender with ImageOrPrintOptions (300 dpi, JPEG, OnePagePerSheet) to render the first worksheet to a temporary JPEG file, calls a stub method that can be replaced with an AWS S3/Azure Blob/Google Cloud Storage SDK to upload the image to a specified bucket, and finally removes the temporary file while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: WorksheetToJpegAndUpload <excelPath> <bucketName> <objectKey> [region]");
                return;
            }

            string excelPath = args[0];
            string bucketName = args[1];
            string objectKey = args[2];
            string regionName = args.Length >= 4 ? args[3] : "us-east-1";

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            // Temporary local file for the JPEG image
            string tempJpegPath = Path.Combine(Path.GetTempPath(), $"worksheet_{Guid.NewGuid()}.jpg");

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Render the first worksheet

                // Set rendering options for JPEG
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true // Ensure the whole sheet fits into one image
                };

                // Render worksheet to JPEG using SheetRender
                SheetRender sheetRender = new SheetRender(worksheet, options);
                if (sheetRender.PageCount == 0)
                {
                    Console.WriteLine("Error: No pages were generated for the worksheet.");
                    return;
                }

                // Render the first (and only) page to a file
                sheetRender.ToImage(0, tempJpegPath);
                Console.WriteLine($"Worksheet rendered to JPEG at '{tempJpegPath}'.");

                // Upload JPEG to cloud storage (stub implementation)
                UploadToCloud(bucketName, objectKey, tempJpegPath, regionName);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary file
                try
                {
                    if (File.Exists(tempJpegPath))
                    {
                        File.Delete(tempJpegPath);
                        Console.WriteLine($"Temporary file '{tempJpegPath}' deleted.");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary file: {cleanupEx.Message}");
                }
            }
        }

        // Stub method to simulate uploading to a cloud bucket.
        private static void UploadToCloud(string bucketName, string objectKey, string filePath, string region)
        {
            try
            {
                // Replace this stub with actual cloud SDK code (e.g., AWS S3, Azure Blob, Google Cloud Storage).
                Console.WriteLine($"[Stub] Uploading '{filePath}' to bucket '{bucketName}' with key '{objectKey}' in region '{region}'.");
                Console.WriteLine("Upload completed successfully (stub).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Upload failed: {ex.Message}");
            }
        }
    }
}
