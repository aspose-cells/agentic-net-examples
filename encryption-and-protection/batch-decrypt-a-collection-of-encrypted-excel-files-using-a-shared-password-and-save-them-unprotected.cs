using System;
using System.IO;
using Aspose.Cells;

namespace ExcelBatchDecrypt
{
    class Program
    {
        static void Main(string[] args)
        {
            // Example usage:
            // string sourceFolder = @"C:\EncryptedExcels";
            // string destinationFolder = @"C:\DecryptedExcels";
            // string password = "SharedPassword";
            // DecryptFolder(sourceFolder, destinationFolder, password);
        }

        /// <summary>
        /// Decrypts all encrypted Excel files in the source folder using the provided password
        /// and saves them unprotected to the destination folder.
        /// </summary>
        /// <param name="sourceFolder">Folder containing encrypted Excel files.</param>
        /// <param name="destinationFolder">Folder where decrypted files will be saved.</param>
        /// <param name="password">Shared password for all encrypted files.</param>
        public static void DecryptFolder(string sourceFolder, string destinationFolder, string password)
        {
            // Ensure destination folder exists
            if (!Directory.Exists(destinationFolder))
                Directory.CreateDirectory(destinationFolder);

            // Get all Excel files (xls, xlsx, xlsm) in the source folder
            string[] excelFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in excelFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xls" && extension != ".xlsx" && extension != ".xlsm")
                    continue; // Skip non‑Excel files

                try
                {
                    // Load the encrypted workbook using the shared password
                    LoadOptions loadOptions = new LoadOptions
                    {
                        Password = password
                    };
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Remove encryption by clearing the password setting
                    workbook.Settings.Password = null;

                    // Build the output file path (same name, different folder)
                    string fileName = Path.GetFileName(filePath);
                    string outputPath = Path.Combine(destinationFolder, fileName);

                    // Save the workbook without any protection
                    workbook.Save(outputPath);
                }
                catch (Exception ex)
                {
                    // Log or handle errors (e.g., wrong password, corrupted file)
                    Console.WriteLine($"Failed to decrypt '{filePath}': {ex.Message}");
                }
            }
        }
    }
}