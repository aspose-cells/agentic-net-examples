// Title: Render an Excel worksheet to PNG and upload it to Azure Blob Storage with custom metadata using Aspose.Cells for .NET
// Common Searches: how to render an Excel worksheet as PNG with Aspose.Cells and store it in Azure Blob Storage | c# upload worksheet image to Azure Blob and set custom metadata | example of using Aspose.Cells to generate high‑resolution PNG from a sheet and upload to Azure | store Excel sheet image in Azure Blob with category metadata using .NET | Azure.Storage.Blobs upload PNG file with metadata from C# application
// Tags: Aspose.Cells PNG rendering of worksheets | Azure Blob image upload via BlobUploadOptions | C# add metadata to Azure blob | high‑resolution PNG generation from Excel workbook | using Azure.Storage.Blobs SDK for image storage

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

#if USE_AZURE
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
#endif

namespace WorksheetImageToAzureBlob
{
    // The sample loads an Excel workbook, renders the first worksheet to a high‑resolution PNG using Aspose.Cells, and uploads the image to an Azure Blob container with custom metadata (category, createdby, uploadedon) and the appropriate content type. If the Azure SDK is unavailable, the PNG is saved locally and the metadata is displayed on the console.
    class Program
    {
        static void Main(string[] args)
        {
            // ==== Configuration ====
            const string excelFilePath = "input.xlsx";

            // Azure Blob Storage connection string – read from environment variable for security
            string connectionString = Environment.GetEnvironmentVariable("AZURE_STORAGE_CONNECTION_STRING");
            if (string.IsNullOrWhiteSpace(connectionString))
            {
                Console.Error.WriteLine("Error: AZURE_STORAGE_CONNECTION_STRING environment variable is not set.");
                return;
            }

            // Custom metadata (keys are case‑insensitive)
            var metadata = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "category", "Finance" },
                { "createdby", "WorksheetImageToAzureBlobApp" },
                { "uploadedon", DateTime.UtcNow.ToString("o") }
            };

            try
            {
                // ==== Load workbook and render worksheet to PNG ====
                if (!File.Exists(excelFilePath))
                {
                    Console.Error.WriteLine($"Error: Excel file not found at path '{excelFilePath}'.");
                    return;
                }

                using (Workbook workbook = new Workbook(excelFilePath))
                {
                    Worksheet worksheet = workbook.Worksheets[0]; // first worksheet

                    // Rendering options
                    ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                    {
                        ImageType = Aspose.Cells.Drawing.ImageType.Png,
                        OnePagePerSheet = true,
                        HorizontalResolution = 300,
                        VerticalResolution = 300
                    };

                    // Render to a memory stream
                    using (MemoryStream imageStream = new MemoryStream())
                    {
                        try
                        {
                            // SheetRender does not implement IDisposable, so instantiate normally
                            SheetRender sheetRender = new SheetRender(worksheet, renderOptions);
                            sheetRender.ToImage(0, imageStream);
                            sheetRender.Dispose(); // release resources
                        }
                        catch (Exception renderEx)
                        {
                            Console.Error.WriteLine("Error during worksheet rendering:");
                            Console.Error.WriteLine(renderEx.Message);
                            return;
                        }

                        imageStream.Position = 0; // reset for upload

#if USE_AZURE
                        // ==== Upload to Azure Blob Storage with metadata ====
                        const string containerName = "worksheet-images";
                        const string blobName = "worksheet_page1.png";

                        try
                        {
                            var blobServiceClient = new BlobServiceClient(connectionString);
                            var containerClient = blobServiceClient.GetBlobContainerClient(containerName);
                            containerClient.CreateIfNotExists();

                            var blobClient = containerClient.GetBlobClient(blobName);

                            var uploadOptions = new BlobUploadOptions
                            {
                                Metadata = metadata,
                                HttpHeaders = new BlobHttpHeaders { ContentType = "image/png" }
                            };

                            blobClient.Upload(imageStream, uploadOptions);
                            Console.WriteLine($"Success: Worksheet image uploaded to blob '{blobName}' in container '{containerName}'.");
                        }
                        catch (Exception uploadEx)
                        {
                            Console.Error.WriteLine("Error during blob upload:");
                            Console.Error.WriteLine(uploadEx.Message);
                        }
#else
                        // ==== Fallback: Save image locally (Azure SDK not available) ====
                        const string blobName = "worksheet_page1.png";
                        string localOutputPath = Path.Combine(Environment.CurrentDirectory, blobName);
                        using (FileStream fileStream = new FileStream(localOutputPath, FileMode.Create, FileAccess.Write))
                        {
                            imageStream.CopyTo(fileStream);
                        }

                        Console.WriteLine($"Info: Azure SDK not available. Image saved locally to '{localOutputPath}'.");
                        Console.WriteLine("Applied metadata (not stored in Azure):");
                        foreach (var kvp in metadata)
                        {
                            Console.WriteLine($"  {kvp.Key}: {kvp.Value}");
                        }
#endif
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
