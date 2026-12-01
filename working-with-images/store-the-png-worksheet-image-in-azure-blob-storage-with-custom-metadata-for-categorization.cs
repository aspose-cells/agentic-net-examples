// Title: Render an Excel worksheet to a PNG image and upload it to Azure Blob Storage with custom metadata using Aspose.Cells for .NET
// Common Searches: C# how to convert an Excel worksheet to PNG and save it directly to Azure Blob Storage | Aspose.Cells render worksheet as PNG and add custom metadata before uploading to Azure Blob | Upload image stream to Azure Blob with metadata using reflection in .NET | Set content type for PNG blobs and include custom metadata in Azure Storage with Aspose.Cells | Save Excel sheet as PNG to Azure Blob without compile‑time Azure SDK reference
// Tags: Aspose.Cells PNG worksheet rendering | Azure Blob Storage custom metadata upload | C# reflection Azure.Storage.Blobs integration | image/png content type for Azure blobs | Excel to PNG conversion using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsAzureBlobDemo
{
    // The sample loads an Excel workbook, renders the first worksheet to a PNG image with Aspose.Cells, creates a dictionary of custom metadata (Category, CreatedBy, CreatedOn), and uploads the image stream to a specified Azure Blob container. The upload uses reflection to load the Azure.Storage.Blobs SDK at runtime, sets BlobUploadOptions with the metadata and the PNG content type, and invokes the Upload method.
    class Program
    {
        // Adjust these constants as needed for your environment
        private const string ExcelFilePath = "input.xlsx";               // Path to the source Excel workbook
        private const string BlobConnectionString = "<YOUR_AZURE_BLOB_CONNECTION_STRING>"; // Azure Blob Storage connection string
        private const string BlobContainerName = "worksheet-images";    // Target container name (must exist)
        private const string BlobFileName = "worksheet_page0.png";      // Name of the blob to create

        static void Main(string[] args)
        {
            try
            {
                // 1. Load the workbook
                if (!File.Exists(ExcelFilePath))
                {
                    Console.Error.WriteLine($"Error: Excel file not found at path '{ExcelFilePath}'.");
                    return;
                }

                Workbook workbook = new Workbook(ExcelFilePath);
                Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet; adjust as needed

                // 2. Configure rendering options for PNG
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,               // Render the whole sheet as a single page
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // 3. Render the first (and only) page to a memory stream
                using (MemoryStream imageStream = new MemoryStream())
                {
                    SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                    if (sheetRender.PageCount == 0)
                    {
                        Console.Error.WriteLine("Error: No pages were generated for the worksheet.");
                        return;
                    }

                    // Render page 0 (first page) directly to the stream
                    sheetRender.ToImage(0, imageStream);
                    imageStream.Position = 0; // Reset stream position before upload

                    // 4. Prepare custom metadata
                    IDictionary<string, string> metadata = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                    {
                        { "Category", "Finance" },
                        { "CreatedBy", Environment.UserName },
                        { "CreatedOn", DateTime.UtcNow.ToString("o") } // ISO 8601 format
                    };

                    // 5. Upload to Azure Blob Storage using reflection (avoids compile‑time dependency on Azure SDK)
                    try
                    {
                        UploadToBlob(imageStream, BlobConnectionString, BlobContainerName, BlobFileName, metadata);
                        Console.WriteLine("Upload successful.");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Blob upload failed: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static void UploadToBlob(Stream data,
                                         string connectionString,
                                         string containerName,
                                         string blobName,
                                         IDictionary<string, string> metadata)
        {
            try
            {
                // Load Azure.Storage.Blobs assembly at runtime
                Assembly blobAssembly = AppDomain.CurrentDomain.GetAssemblies()
                    .FirstOrDefault(a => a.GetName().Name.Equals("Azure.Storage.Blobs", StringComparison.OrdinalIgnoreCase))
                    ?? Assembly.Load("Azure.Storage.Blobs");

                if (blobAssembly == null)
                    throw new InvalidOperationException("Azure.Storage.Blobs assembly could not be loaded.");

                // Types we need
                Type blobServiceClientType = blobAssembly.GetType("Azure.Storage.Blobs.BlobServiceClient")
                    ?? throw new TypeLoadException("BlobServiceClient type not found.");
                Type blobContainerClientType = blobAssembly.GetType("Azure.Storage.Blobs.BlobContainerClient")
                    ?? throw new TypeLoadException("BlobContainerClient type not found.");
                Type blobClientType = blobAssembly.GetType("Azure.Storage.Blobs.BlobClient")
                    ?? throw new TypeLoadException("BlobClient type not found.");
                Type blobUploadOptionsType = blobAssembly.GetType("Azure.Storage.Blobs.Models.BlobUploadOptions")
                    ?? throw new TypeLoadException("BlobUploadOptions type not found.");
                Type blobHttpHeadersType = blobAssembly.GetType("Azure.Storage.Blobs.Models.BlobHttpHeaders")
                    ?? throw new TypeLoadException("BlobHttpHeaders type not found.");

                // Create BlobServiceClient
                object serviceClient = Activator.CreateInstance(blobServiceClientType, connectionString);

                // Get container client
                MethodInfo getContainerMethod = blobServiceClientType.GetMethod("GetBlobContainerClient", new[] { typeof(string) })
                    ?? throw new MissingMethodException("GetBlobContainerClient method not found.");
                object containerClient = getContainerMethod.Invoke(serviceClient, new object[] { containerName });

                // Ensure container exists
                MethodInfo createIfNotExistsMethod = blobContainerClientType.GetMethod("CreateIfNotExists", Type.EmptyTypes)
                    ?? throw new MissingMethodException("CreateIfNotExists method not found.");
                createIfNotExistsMethod.Invoke(containerClient, null);

                // Get blob client
                MethodInfo getBlobMethod = blobContainerClientType.GetMethod("GetBlobClient", new[] { typeof(string) })
                    ?? throw new MissingMethodException("GetBlobClient method not found.");
                object blobClient = getBlobMethod.Invoke(containerClient, new object[] { blobName });

                // Prepare upload options
                object uploadOptions = Activator.CreateInstance(blobUploadOptionsType);
                PropertyInfo metadataProp = blobUploadOptionsType.GetProperty("Metadata")
                    ?? throw new MissingMemberException("Metadata property not found.");
                metadataProp.SetValue(uploadOptions, metadata);

                // Set HTTP headers (Content-Type)
                object httpHeaders = Activator.CreateInstance(blobHttpHeadersType);
                PropertyInfo contentTypeProp = blobHttpHeadersType.GetProperty("ContentType")
                    ?? throw new MissingMemberException("ContentType property not found.");
                contentTypeProp.SetValue(httpHeaders, "image/png");
                PropertyInfo httpHeadersProp = blobUploadOptionsType.GetProperty("HttpHeaders")
                    ?? throw new MissingMemberException("HttpHeaders property not found.");
                httpHeadersProp.SetValue(uploadOptions, httpHeaders);

                // Perform upload
                MethodInfo uploadMethod = blobClientType.GetMethod("Upload", new[] { typeof(Stream), blobUploadOptionsType })
                    ?? throw new MissingMethodException("Upload method not found.");
                uploadMethod.Invoke(blobClient, new object[] { data, uploadOptions });
            }
            catch (Exception ex)
            {
                // Wrap and rethrow to allow caller to handle
                throw new InvalidOperationException($"Failed to upload blob: {ex.Message}", ex);
            }
        }
    }
}
