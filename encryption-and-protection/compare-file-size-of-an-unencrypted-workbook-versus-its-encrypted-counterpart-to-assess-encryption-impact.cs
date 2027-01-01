// Title: Determine the size increase of an XLSX workbook after applying password encryption with Aspose.Cells for .NET (C#)
// Common Searches: how to calculate XLSX file size difference after password protecting with Aspose.Cells in C# | measure encryption overhead on Excel workbook using Aspose.Cells .NET | C# code to compare unencrypted and encrypted Excel file sizes with Aspose.Cells | Aspose.Cells get byte size of password‑protected workbook | evaluate impact of workbook encryption on file size using Aspose.Cells for .NET
// Tags: Aspose.Cells encrypt workbook file size | XLSX encryption size overhead C# | compare unencrypted and encrypted workbook sizes | password protection file size impact Aspose.Cells | calculate encrypted Excel file size Aspose

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptionImpactDemo
{
    // The sample creates a simple workbook, saves it as an unencrypted XLSX file, then applies a password to encrypt it and saves a second file. It verifies encryption status, reads both files' byte lengths, computes the percentage size increase caused by encryption, and prints the results.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a simple workbook with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(2.5);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(1.8);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                workbook.CalculateFormula();

                // Define temporary file paths
                string unencryptedPath = Path.Combine(Path.GetTempPath(), "unencrypted.xlsx");
                string encryptedPath = Path.Combine(Path.GetTempPath(), "encrypted.xlsx");

                // Save the workbook without encryption
                workbook.Save(unencryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Unencrypted workbook saved to: {unencryptedPath}");

                // Verify that the saved file is not encrypted
                bool isUnencryptedEncrypted = new Workbook(unencryptedPath).Settings.IsEncrypted;
                Console.WriteLine($"IsEncrypted (unencrypted file): {isUnencryptedEncrypted}");

                // Apply password protection for encryption
                workbook.Settings.Password = "SecretPassword123";

                // Save the workbook with encryption
                workbook.Save(encryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook saved to: {encryptedPath}");

                // Verify that the saved file reports as encrypted
                bool isEncryptedEncrypted = new Workbook(encryptedPath, new LoadOptions { Password = "SecretPassword123" }).Settings.IsEncrypted;
                Console.WriteLine($"IsEncrypted (encrypted file): {isEncryptedEncrypted}");

                // Retrieve file sizes
                long unencryptedSize = new FileInfo(unencryptedPath).Length;
                long encryptedSize = new FileInfo(encryptedPath).Length;

                Console.WriteLine();
                Console.WriteLine("File size comparison:");
                Console.WriteLine($"Unencrypted size: {unencryptedSize} bytes");
                Console.WriteLine($"Encrypted   size: {encryptedSize} bytes");

                double percentIncrease = 0;
                if (unencryptedSize > 0)
                {
                    percentIncrease = ((double)(encryptedSize - unencryptedSize) / unencryptedSize) * 100;
                }

                Console.WriteLine($"Size increase due to encryption: {percentIncrease:F2}%");

                // Optional cleanup (uncomment to delete temporary files)
                // File.Delete(unencryptedPath);
                // File.Delete(encryptedPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
