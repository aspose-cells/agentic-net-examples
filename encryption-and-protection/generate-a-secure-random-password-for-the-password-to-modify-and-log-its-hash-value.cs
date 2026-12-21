// Title: Create a cryptographically strong random password, compute its SHA‑256 hash, and use it to write‑protect an Excel workbook with Aspose.Cells in C#
// Common Searches: C# generate a random Base64 password for Aspose.Cells workbook write protection | how to compute SHA256 hash of a workbook protection password using Aspose.Cells | set write protection on an Excel file with a secure password in Aspose.Cells C# example | validate Aspose.Cells write protection password programmatically in C# | protect Excel workbook with random password and verify using Aspose.Cells API
// Tags: Aspose.Cells random password write protection | cryptographic password generation C# | SHA256 checksum for workbook password | write protection password verification Aspose.Cells | Excel write protection using Aspose.Cells API

using System;
using System.Text;
using System.Security.Cryptography;
using Aspose.Cells;

// The sample generates a 16‑byte cryptographically secure random password, encodes it as a Base64 string, computes its SHA‑256 hash in hexadecimal, assigns the password to the WriteProtection settings of a new Aspose.Cells Workbook, validates the password, and saves the protected workbook as 'ProtectedWorkbook.xlsx', with full exception handling.
class Program
{
    static void Main()
    {
        try
        {
            // Generate a secure random password (16 bytes -> 22 Base64 characters)
            string password = GenerateSecurePassword(16);
            Console.WriteLine("Generated password (to modify): " + password);

            // Compute SHA256 hash of the password
            string passwordHash = ComputeSha256Hash(password);
            Console.WriteLine("SHA256 hash of password: " + passwordHash);

            // Create a new workbook and apply write‑protection using the generated password
            Workbook workbook = new Workbook();
            workbook.Settings.WriteProtection.Password = password;
            workbook.Settings.WriteProtection.Author = Environment.UserName;
            workbook.Settings.WriteProtection.RecommendReadOnly = true;

            // Verify that the password was set correctly
            bool isValid = workbook.Settings.WriteProtection.ValidatePassword(password);
            Console.WriteLine("Password validation result: " + isValid);

            // Save the protected workbook
            const string outputPath = "ProtectedWorkbook.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    // Generates a cryptographically strong random password and returns it as a Base64 string
    private static string GenerateSecurePassword(int byteLength)
    {
        byte[] randomBytes = new byte[byteLength];
        using (RandomNumberGenerator rng = RandomNumberGenerator.Create())
        {
            rng.GetBytes(randomBytes);
        }
        // Base64 provides printable characters; trim padding for cleanliness
        return Convert.ToBase64String(randomBytes).TrimEnd('=');
    }

    // Computes the SHA256 hash of the supplied string and returns it as a hex string
    private static string ComputeSha256Hash(string input)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(input));
            StringBuilder sb = new StringBuilder();
            foreach (byte b in hashBytes)
            {
                sb.Append(b.ToString("x2"));
            }
            return sb.ToString();
        }
    }
}
