// Title: Encrypt an Excel workbook with a password and validate its integrity using a SHA‑256 checksum in C# (Aspose.Cells)
// Common Searches: C# Aspose.Cells encrypt workbook with password and save as .xlsx | How to compute SHA‑256 hash for a password‑protected Excel file in .NET | Verify integrity of an encrypted .xlsx file using checksum in C# | Aspose.Cells example for workbook protection and tamper detection | Generate and compare SHA256 checksum of encrypted Excel workbook in C#
// Tags: Aspose.Cells workbook password protection | SHA256 checksum generation for encrypted Excel | C# verify encrypted .xlsx integrity | Aspose.Cells save encrypted workbook | checksum validation of password protected Excel file

using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;

// The sample creates a simple workbook, applies a password via Workbook.Settings.Password to encrypt it, saves the file as an encrypted .xlsx, computes a SHA‑256 hash of the saved file, writes the hash to a .sha256 file, and later verifies the workbook's integrity by recomputing and comparing the checksum.
class Program
{
    // Paths used in the demo
    private const string EncryptedFilePath = "encrypted.xlsx";
    private const string ChecksumFilePath = "encrypted.sha256";

    static void Main()
    {
        try
        {
            // 1. Create a simple workbook with some data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);
            sheet.Cells["A4"].PutValue("Total:");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
            workbook.CalculateFormula();

            // 2. Encrypt the workbook with a password
            // The Password property belongs to WorkbookSettings and protects the file
            // from being opened without the correct password.
            workbook.Settings.Password = "Secret123";

            // Save the encrypted workbook
            workbook.Save(EncryptedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook encrypted and saved to '{EncryptedFilePath}'.");

            // 3. Compute a SHA‑256 checksum of the encrypted file
            string checksum = ComputeSha256Checksum(EncryptedFilePath);
            File.WriteAllText(ChecksumFilePath, checksum);
            Console.WriteLine($"Checksum computed and stored in '{ChecksumFilePath}'.");
            Console.WriteLine($"Checksum: {checksum}");

            // 4. Verify the checksum – this simulates a tamper‑check later on
            bool isIntact = VerifyChecksum(EncryptedFilePath, ChecksumFilePath);
            Console.WriteLine(isIntact
                ? "Verification succeeded: the encrypted file has not been tampered with."
                : "Verification failed: the encrypted file may have been altered.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    private static string ComputeSha256Checksum(string filePath)
    {
        using (FileStream stream = File.OpenRead(filePath))
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hash = sha256.ComputeHash(stream);
            return BitConverter.ToString(hash).Replace("-", string.Empty);
        }
    }

    /// <summary>
    /// Reads the stored checksum and compares it with a freshly computed one.
    /// Returns true if they match.
    /// </summary>
    private static bool VerifyChecksum(string filePath, string checksumFilePath)
    {
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File to verify does not exist: {filePath}");
            return false;
        }

        if (!File.Exists(checksumFilePath))
        {
            Console.WriteLine($"Checksum file does not exist: {checksumFilePath}");
            return false;
        }

        string storedChecksum = File.ReadAllText(checksumFilePath).Trim();
        string currentChecksum = ComputeSha256Checksum(filePath);

        Console.WriteLine($"Stored checksum : {storedChecksum}");
        Console.WriteLine($"Current checksum: {currentChecksum}");

        return string.Equals(storedChecksum, currentChecksum, StringComparison.OrdinalIgnoreCase);
    }
}
