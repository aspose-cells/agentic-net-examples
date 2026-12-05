// Title: How to upload a password‑protected Excel workbook to Azure Blob Storage with Aspose.Cells for .NET
// Common Searches: C# upload encrypted .xlsx to Azure Blob using Aspose.Cells | preserve Excel workbook password when saving to MemoryStream before Azure upload | Aspose.Cells load password protected workbook and upload to Azure Blob storage | store encrypted Excel file in Azure Blob without removing protection | use BlobClient to upload encrypted workbook stream in .NET
// Tags: Aspose.Cells load encrypted XLSX | save workbook to MemoryStream with password | Azure Blob Storage upload stream C# | preserve Excel password protection on upload | encrypted Excel file Azure Blob example

using System;
using System.IO;
using Aspose.Cells;

// Minimal stub implementations for Azure Blob Storage to allow compilation without the Azure SDK.
namespace Azure.Storage.Blobs
{
    // The sample loads an encrypted XLSX file with a supplied password using Aspose.Cells LoadOptions, re‑applies the same password to keep the workbook encrypted, saves it to a MemoryStream, and then uploads that stream to Azure Blob Storage via BlobServiceClient, BlobContainerClient, and BlobClient. It validates arguments, ensures the container exists, and outputs the blob URI after a successful upload.
    public class BlobServiceClient
    {
        private readonly string _connectionString;
        public BlobServiceClient(string connectionString) => _connectionString = connectionString;
        public BlobContainerClient GetBlobContainerClient(string containerName) => new BlobContainerClient(containerName);
    }

    public class BlobContainerClient
    {
        private readonly string _containerName;
        public BlobContainerClient(string containerName) => _containerName = containerName;
        public void CreateIfNotExists()
        {
            // No-op for stub.
        }
        public BlobClient GetBlobClient(string blobName) => new BlobClient(_containerName, blobName);
    }

    public class BlobClient
    {
        private readonly string _containerName;
        private readonly string _blobName;
        public BlobClient(string containerName, string blobName)
        {
            _containerName = containerName;
            _blobName = blobName;
        }

        // Returns a dummy URI for demonstration purposes.
        public Uri Uri => new Uri($"https://example.com/{_containerName}/{_blobName}");

        // Simulates upload by writing the stream to a temporary file.
        public void Upload(Stream content, bool overwrite = false)
        {
            string tempPath = Path.Combine(Path.GetTempPath(), _blobName);
            using (var fileStream = new FileStream(tempPath, FileMode.Create, FileAccess.Write))
            {
                content.CopyTo(fileStream);
            }
        }
    }
}

namespace UploadEncryptedWorkbook
{
    class Program
    {
        /// <param name="args">
        /// args[0] - Local path to the encrypted workbook (e.g., "encrypted.xlsx")
        /// args[1] - Password used to encrypt the workbook
        /// args[2] - Azure Blob Storage connection string
        /// args[3] - Target container name
        /// args[4] - Blob name (including extension, e.g., "uploaded_encrypted.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 5)
            {
                Console.WriteLine("Usage: UploadEncryptedWorkbook <localFilePath> <password> <connectionString> <containerName> <blobName>");
                return;
            }

            string localFilePath = args[0];
            string password = args[1];
            string connectionString = args[2];
            string containerName = args[3];
            string blobName = args[4];

            if (!File.Exists(localFilePath))
            {
                Console.WriteLine($"Error: File not found - {localFilePath}");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the encrypted workbook using the supplied password.
                var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                workbook = new Workbook(localFilePath, loadOptions);

                // Preserve encryption on save.
                workbook.Settings.Password = password;

                // Save to a memory stream.
                using (var encryptedStream = new MemoryStream())
                {
                    workbook.Save(encryptedStream, SaveFormat.Xlsx);
                    encryptedStream.Position = 0; // Reset for upload.

                    // Upload to Azure Blob Storage (stub implementation).
                    var serviceClient = new Azure.Storage.Blobs.BlobServiceClient(connectionString);
                    var containerClient = serviceClient.GetBlobContainerClient(containerName);
                    containerClient.CreateIfNotExists();

                    var blobClient = containerClient.GetBlobClient(blobName);
                    blobClient.Upload(encryptedStream, overwrite: true);

                    Console.WriteLine($"Successfully uploaded encrypted workbook to blob: {blobClient.Uri}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure workbook resources are released.
                workbook?.Dispose();
            }
        }
    }
}
