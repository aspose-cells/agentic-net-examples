// Title: Calculate and Verify SHA‑256 Hash of a Password‑Protected XLSX Workbook Using Aspose.Cells for .NET
// Common Searches: how to compute SHA256 hash of an encrypted Excel file with Aspose.Cells in C# | verify integrity of a password protected XLSX workbook using SHA‑256 in .NET | recalculate file hash after loading a protected workbook with Aspose.Cells | C# example for hashing an Aspose.Cells encrypted workbook | compare SHA256 hash before and after opening a protected Excel file
// Tags: encrypted XLSX hash calculation with Aspose.Cells | Aspose.Cells write protection password encryption | load password protected Excel workbook using LoadOptions | hash verification of encrypted workbook .NET | re‑hash workbook after reload with Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsSha256Demo
{
    // The sample creates a workbook, applies write‑protection to encrypt it, saves the file, computes its SHA‑256 hash, then reloads the workbook with the password and recomputes the hash to confirm that the hashes match, demonstrating integrity verification of an encrypted Excel file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbook files
            string originalPath = "OriginalWorkbook.xlsx";
            string encryptedPath = "EncryptedWorkbook.xlsx";

            // Password to encrypt the workbook
            const string workbookPassword = "StrongPassword123!";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and populate some data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill a few cells with sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(15);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // Save the original (unencrypted) workbook – optional, just for reference
                workbook.Save(originalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalPath}'.");

                // ------------------------------------------------------------
                // 2. Encrypt the workbook using password protection
                // ------------------------------------------------------------
                // Apply write protection (this encrypts the file)
                workbook.Settings.WriteProtection.Password = workbookPassword;

                // Save the encrypted workbook
                workbook.Save(encryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook saved to '{encryptedPath}' with password protection.");

                // ------------------------------------------------------------
                // 3. Compute SHA‑256 hash of the encrypted workbook file
                // ------------------------------------------------------------
                if (!File.Exists(encryptedPath))
                {
                    Console.WriteLine($"Encrypted file not found: {encryptedPath}");
                    return;
                }

                byte[] hashBytes;
                using (FileStream fs = File.OpenRead(encryptedPath))
                using (SHA256 sha256 = SHA256.Create())
                {
                    hashBytes = sha256.ComputeHash(fs);
                }

                // Convert hash to a readable hex string
                string hashString = BitConverter.ToString(hashBytes).Replace("-", string.Empty);
                Console.WriteLine($"SHA‑256 hash of encrypted workbook: {hashString}");

                // ------------------------------------------------------------
                // 4. (Optional) Verify that the workbook can be opened with the password
                // ------------------------------------------------------------
                if (!File.Exists(encryptedPath))
                {
                    Console.WriteLine($"Encrypted file not found for loading: {encryptedPath}");
                    return;
                }

                LoadOptions loadOptions = new LoadOptions
                {
                    Password = workbookPassword
                };

                Workbook encryptedWorkbook = new Workbook(encryptedPath, loadOptions);
                Console.WriteLine("Encrypted workbook successfully opened with the provided password.");

                // Re‑compute hash after loading (should be identical)
                byte[] rehashBytes;
                using (MemoryStream ms = new MemoryStream())
                {
                    // Save to memory stream without changing encryption (preserve original bytes)
                    encryptedWorkbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0;
                    using (SHA256 sha256 = SHA256.Create())
                    {
                        rehashBytes = sha256.ComputeHash(ms);
                    }
                }

                string rehashString = BitConverter.ToString(rehashBytes).Replace("-", string.Empty);
                Console.WriteLine($"Re‑computed SHA‑256 hash after reload: {rehashString}");
                Console.WriteLine($"Hash match: {hashString.Equals(rehashString, StringComparison.OrdinalIgnoreCase)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
