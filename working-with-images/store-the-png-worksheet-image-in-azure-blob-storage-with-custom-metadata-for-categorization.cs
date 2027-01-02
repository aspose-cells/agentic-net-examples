using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetImageToAzureBlob
{
    class Program
    {
        // Adjust these constants as needed for your environment
        private const string InputExcelPath = "input.xlsx";               // Path to the source Excel file
        private const string AzureConnectionString = "<YOUR_AZURE_CONNECTION_STRING>"; // Azure Storage connection string
        private const string ContainerName = "worksheet-images";          // Target container (will be created if missing)
        private const string BlobName = "sheet1.png";                     // Name of the blob in Azure
        private const string ImageFormat = "png";                         // Image format (png, jpeg, etc.)

        static void Main(string[] args)
        {
            Workbook workbook = null;

            try
            {
                // Validate input file
                if (!File.Exists(InputExcelPath))
                {
                    Console.Error.WriteLine($"Error: Input file '{InputExcelPath}' does not exist.");
                    return;
                }

                // Load workbook
                workbook = new Workbook(InputExcelPath);
                Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet; adjust index if needed

                // Configure rendering options
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,               // Render the whole sheet onto a single page
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render worksheet to a memory stream
                using (MemoryStream imageStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, renderOptions);
                    // Render first (and only) page because OnePagePerSheet = true
                    renderer.ToImage(0, imageStream);
                    imageStream.Position = 0; // Reset stream position before upload

                    // ---------- Azure Blob upload (using reflection to avoid compile‑time dependency) ----------
                    try
                    {
                        // Create BlobServiceClient via reflection
                        Type serviceClientType = Type.GetType("Azure.Storage.Blobs.BlobServiceClient, Azure.Storage.Blobs");
                        if (serviceClientType == null)
                            throw new InvalidOperationException("Azure.Storage.Blobs assembly not found.");

                        dynamic serviceClient = Activator.CreateInstance(serviceClientType, AzureConnectionString);

                        // Get container client
                        dynamic containerClient = serviceClient.GetBlobContainerClient(ContainerName);
                        containerClient.CreateIfNotExists();

                        // Get blob client
                        dynamic blobClient = containerClient.GetBlobClient(BlobName);

                        // Define custom metadata for categorization
                        IDictionary<string, string> metadata = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                        {
                            { "Category", "Finance" },
                            { "CreatedBy", "WorksheetImageToAzureBlobApp" },
                            { "CreatedOn", DateTime.UtcNow.ToString("o") } // ISO 8601 format
                        };

                        // Upload the image
                        blobClient.Upload(imageStream);

                        // Apply metadata
                        blobClient.SetMetadata(metadata);

                        Console.WriteLine("Upload successful. Blob URL: " + blobClient.Uri);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Azure upload error: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
            finally
            {
                // Ensure workbook resources are released
                workbook?.Dispose();
            }
        }
    }
}