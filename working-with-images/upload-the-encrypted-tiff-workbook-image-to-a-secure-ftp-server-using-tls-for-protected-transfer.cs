using System;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsFtpUpload
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        static void Main(string[] args)
        {
            // -------------------- Configuration --------------------
            // Path to the temporary TIFF file that will be generated.
            const string localTiffPath = "workbook_image.tiff";

            // FTP server details (replace with real values or read from a config file).
            const string ftpHost = "ftps://your-secure-ftp-server.com";
            const string ftpUsername = "ftp_user";
            const string ftpPassword = "ftp_password";

            // Remote path on the FTP server where the file will be stored.
            const string remoteFilePath = "/uploads/workbook_image.tiff";

            // Optional: If you want to encrypt the TIFF before upload, set this to true.
            const bool encryptBeforeUpload = true;

            // Encryption key (must be 16, 24 or 32 bytes for AES). In a real scenario store securely.
            byte[] aesKey = new byte[32]; // 256‑bit key
            byte[] aesIv  = new byte[16]; // 128‑bit IV
            // For demo purposes we fill them with deterministic data.
            for (int i = 0; i < aesKey.Length; i++) aesKey[i] = (byte)(i + 1);
            for (int i = 0; i < aesIv.Length; i++)  aesIv[i]  = (byte)(i + 1);

            try
            {
                // -------------------- 1. Create a workbook --------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Aspose.Cells FTPS Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(12345);

                // -------------------- 2. Render workbook to TIFF --------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    // Optional: set a higher color depth if needed
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the whole workbook as a single TIFF image
                WorkbookRender renderer = new WorkbookRender(workbook, imgOptions);
                renderer.ToImage(localTiffPath); // saves the TIFF to disk
                Console.WriteLine($"TIFF image generated at: {Path.GetFullPath(localTiffPath)}");

                // -------------------- 3. (Optional) Encrypt the TIFF --------------------
                string fileToUploadPath = localTiffPath;
                if (encryptBeforeUpload)
                {
                    string encryptedPath = Path.ChangeExtension(localTiffPath, ".enc");
                    EncryptFileAes(localTiffPath, encryptedPath, aesKey, aesIv);
                    Console.WriteLine($"File encrypted to: {Path.GetFullPath(encryptedPath)}");
                    fileToUploadPath = encryptedPath;
                }

                // -------------------- 4. Upload via FTPS (FTP over TLS) --------------------
                UploadFileFtps(ftpHost, ftpUsername, ftpPassword, remoteFilePath, fileToUploadPath);
                Console.WriteLine("Upload completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary files
                TryDeleteFile(localTiffPath);
                if (encryptBeforeUpload)
                {
                    string encryptedPath = Path.ChangeExtension(localTiffPath, ".enc");
                    TryDeleteFile(encryptedPath);
                }
            }
        }

        /// <summary>
        /// Encrypts a file using AES (CBC mode) and writes the encrypted data to a new file.
        /// The output format is: [IV][CipherText].
        /// </summary>
        private static void EncryptFileAes(string inputPath, string outputPath, byte[] key, byte[] iv)
        {
            using (FileStream inputFs = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            using (FileStream outputFs = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
            using (Aes aes = Aes.Create())
            {
                aes.Key = key;
                aes.IV = iv;
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;

                // Write IV at the beginning (helps the receiver)
                outputFs.Write(iv, 0, iv.Length);

                using (CryptoStream cryptoStream = new CryptoStream(outputFs, aes.CreateEncryptor(), CryptoStreamMode.Write))
                {
                    inputFs.CopyTo(cryptoStream);
                }
            }
        }

        /// <summary>
        /// Uploads a local file to an FTPS server using TLS (EnableSsl = true).
        /// </summary>
        private static void UploadFileFtps(string ftpHost, string username, string password,
                                           string remotePath, string localFilePath)
        {
            // Build the full URI (ensure it starts with ftps://)
            string uri = $"{ftpHost.TrimEnd('/')}{remotePath}";
            FtpWebRequest request = (FtpWebRequest)WebRequest.Create(uri);
            request.Method = WebRequestMethods.Ftp.UploadFile;
            request.Credentials = new NetworkCredential(username, password);
            request.EnableSsl = true;               // Force TLS/SSL
            request.UseBinary = true;               // Binary mode for image data
            request.KeepAlive = false;              // Close connection after operation

            // Load the file data
            byte[] fileContents = File.ReadAllBytes(localFilePath);
            request.ContentLength = fileContents.Length;

            // Write data to request stream
            using (Stream requestStream = request.GetRequestStream())
            {
                requestStream.Write(fileContents, 0, fileContents.Length);
            }

            // Get the response to ensure the upload succeeded
            using (FtpWebResponse response = (FtpWebResponse)request.GetResponse())
            {
                Console.WriteLine($"FTP Status: {response.StatusDescription}");
            }
        }

        /// <summary>
        /// Attempts to delete a file; ignores any exception (used for cleanup).
        /// </summary>
        private static void TryDeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
                // Swallow any exception – cleanup is best‑effort.
            }
        }
    }
}