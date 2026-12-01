// Title: Save an encrypted Excel workbook to a cloud storage stream using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells save password‑protected workbook to a MemoryStream for cloud upload | how to preserve Excel encryption metadata when streaming an XLSX file with Aspose.Cells | load encrypted workbook from a stream using Aspose.Cells LoadOptions password | verify IsEncrypted flag after saving an encrypted workbook in C# Aspose.Cells
// Tags: encrypt workbook with Aspose.Cells password | save encrypted workbook to MemoryStream | Aspose.Cells SaveFormat.Xlsx encrypted output | load encrypted workbook from stream using LoadOptions | preserve encryption metadata when streaming Excel file

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptedWorkbookToCloud
{
    // The example creates a simple workbook, applies a password via Workbook.Settings.Password to encrypt it, saves the encrypted workbook directly to a MemoryStream in XLSX format, reloads the stream with LoadOptions.Password to confirm the IsEncrypted flag and password are retained, and demonstrates how the resulting stream can be uploaded to cloud storage while preserving encryption metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a simple workbook and protect it with a password.
                // -----------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Recalculate formulas so the total is stored
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Encrypt the workbook with a password.
                // -----------------------------------------------------------------
                const string workbookPassword = "MySecretPassword";
                workbook.Settings.Password = workbookPassword; // Sets encryption password

                Console.WriteLine($"IsEncrypted after setting password: {workbook.Settings.IsEncrypted}");

                // -----------------------------------------------------------------
                // 3. Save the encrypted workbook to a memory stream.
                // -----------------------------------------------------------------
                using (var encryptedStream = new MemoryStream())
                {
                    // Save directly to the stream in XLSX format
                    workbook.Save(encryptedStream, SaveFormat.Xlsx);
                    encryptedStream.Position = 0; // Reset for reading

                    // -----------------------------------------------------------------
                    // 4. Validate that encryption metadata survived the save.
                    // -----------------------------------------------------------------
                    var loadOptions = new LoadOptions { Password = workbookPassword };
                    var loadedWorkbook = new Workbook(encryptedStream, loadOptions);

                    Console.WriteLine($"Loaded workbook IsEncrypted: {loadedWorkbook.Settings.IsEncrypted}");
                    Console.WriteLine($"Password verification succeeded: {loadedWorkbook.Settings.Password == workbookPassword}");

                    // -----------------------------------------------------------------
                    // 5. Save the encrypted stream locally (fallback when cloud not configured).
                    // -----------------------------------------------------------------
                    const string fileName = "encrypted_workbook.xlsx";
                    string localPath = Path.Combine(Directory.GetCurrentDirectory(), fileName);

                    // Ensure the directory exists
                    var directory = Path.GetDirectoryName(localPath);
                    if (!Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    // Write the stream to a file
                    encryptedStream.Position = 0;
                    using (var fileStream = new FileStream(localPath, FileMode.Create, FileAccess.Write))
                    {
                        encryptedStream.CopyTo(fileStream);
                    }

                    Console.WriteLine($"Workbook saved locally to: {localPath}");
                }

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
