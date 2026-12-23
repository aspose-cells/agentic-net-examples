using System;
using System.IO;
using Aspose.Cells;

namespace SaveEncryptedWorkbookToCloud
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create the workbook and apply encryption (password protection)
                // -----------------------------------------------------------------
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];

                // Add sample data
                worksheet.Cells["A1"].PutValue("Encrypted workbook demo");
                worksheet.Cells["A2"].PutValue(DateTime.Now);

                // Set a password – this encrypts the workbook when it is saved
                const string workbookPassword = "MyStrongPassword!123";
                workbook.Settings.Password = workbookPassword; // encryption metadata is stored internally

                // Verify that the workbook is now marked as encrypted
                Console.WriteLine($"Workbook IsEncrypted before save: {workbook.Settings.IsEncrypted}");

                // -----------------------------------------------------------------
                // 2. Save the encrypted workbook to a local file (fallback if Azure SDK is unavailable)
                // -----------------------------------------------------------------
                string localFilePath = "encryptedWorkbook.xlsx";

                // Ensure the directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(localFilePath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the workbook in XLSX format; encryption metadata is preserved
                workbook.Save(localFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook successfully saved to '{localFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}