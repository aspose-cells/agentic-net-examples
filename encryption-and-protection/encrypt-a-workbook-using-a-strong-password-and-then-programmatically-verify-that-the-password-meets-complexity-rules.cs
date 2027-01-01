// Title: Encrypt an XLSX workbook with a strong password and enforce password complexity using Aspose.Cells for .NET
// Common Searches: c# encrypt xlsx workbook with password and validate strength using Aspose.Cells | how to check password complexity before assigning Workbook.Settings.Password in Aspose.Cells | verify that a saved workbook is encrypted after saving with Aspose.Cells .NET | protect a worksheet with a password and use Protection.VerifyPassword in Aspose.Cells | load a password‑protected Excel file with LoadOptions in Aspose.Cells C#
// Tags: Aspose.Cells workbook encryption with password | password complexity validation C# Aspose.Cells | verify workbook IsEncrypted property Aspose.Cells | worksheet protection password verification Aspose.Cells | load encrypted Excel using LoadOptions Aspose.Cells

using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace WorkbookEncryptionDemo
{
    // The example validates a strong password against defined complexity rules, creates a workbook, assigns the password via Workbook.Settings.Password, saves it as an encrypted XLSX file, reloads the file with LoadOptions to confirm the IsEncrypted flag, applies worksheet protection using the same password, and demonstrates password verification with Protection.VerifyPassword.
    class Program
    {
        // Define password complexity requirements
        // Minimum 8 characters, at least one uppercase, one lowercase, one digit, one special character
        private static bool ValidatePasswordComplexity(string password, out string message)
        {
            if (string.IsNullOrEmpty(password))
            {
                message = "Password cannot be empty.";
                return false;
            }

            if (password.Length < 8)
            {
                message = "Password must be at least 8 characters long.";
                return false;
            }

            if (!Regex.IsMatch(password, @"[A-Z]"))
            {
                message = "Password must contain at least one uppercase letter.";
                return false;
            }

            if (!Regex.IsMatch(password, @"[a-z]"))
            {
                message = "Password must contain at least one lowercase letter.";
                return false;
            }

            if (!Regex.IsMatch(password, @"\d"))
            {
                message = "Password must contain at least one digit.";
                return false;
            }

            if (!Regex.IsMatch(password, @"[\W_]"))
            {
                message = "Password must contain at least one special character.";
                return false;
            }

            message = "Password meets complexity requirements.";
            return true;
        }

        static void Main(string[] args)
        {
            // File paths
            const string encryptedFilePath = "EncryptedWorkbook.xlsx";

            // Strong password to be used for encryption
            string password = "Str0ng!Passw0rd#2024";

            // Validate password complexity before applying it
            if (!ValidatePasswordComplexity(password, out string validationMessage))
            {
                Console.WriteLine($"Password validation failed: {validationMessage}");
                return;
            }
            Console.WriteLine($"Password validation succeeded: {validationMessage}");

            try
            {
                // 1. Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                // 2. Apply encryption using the strong password
                workbook.Settings.Password = password;

                // Optional: enforce default encryption when structure is locked
                // workbook.Settings.IsDefaultEncrypted = true;

                // 3. Save the encrypted workbook
                workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved and encrypted at '{encryptedFilePath}'.");

                // 4. Verify that the workbook is indeed encrypted
                Workbook loadedEncrypted = new Workbook(encryptedFilePath, new LoadOptions { Password = password });
                bool isEncrypted = loadedEncrypted.Settings.IsEncrypted;
                Console.WriteLine($"Is the loaded workbook encrypted? {isEncrypted}");

                // 5. Demonstrate password verification using Protection.VerifyPassword on a protected worksheet
                // (This is separate from file encryption but shows API usage)
                Worksheet protectedSheet = loadedEncrypted.Worksheets[0];
                protectedSheet.Protection.AllowDeletingColumn = false;
                protectedSheet.Protection.AllowDeletingRow = false;
                protectedSheet.Protection.Password = password;
                protectedSheet.Protect(ProtectionType.All);

                bool verifyResult = protectedSheet.Protection.VerifyPassword(password);
                Console.WriteLine($"Worksheet protection password verification result: {verifyResult}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
