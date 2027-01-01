// Title: Verify an encrypted Excel workbook password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# verify password of encrypted .xlsx file | LoadOptions.Password usage to test Excel workbook encryption in .NET | Check if Excel workbook is encrypted and validate password with Aspose.Cells | Log result of password validation for protected Excel file in C# | Programmatically open encrypted workbook with correct and incorrect passwords using Aspose.Cells
// Tags: Aspose.Cells password validation for encrypted Excel workbook | LoadOptions.Password Excel encryption .NET | detect encrypted workbook Aspose.Cells | verify workbook encryption password C# | log password verification outcome Aspose.Cells

using System;
using Aspose.Cells;

namespace VerifyWorkbookEncryptionPassword
{
    // The sample creates an Excel workbook, encrypts it with a password, and saves it. It then demonstrates how to detect encryption, attempts to open the file without a password, and uses LoadOptions.Password to load the workbook with both correct and incorrect passwords. For each attempt the code logs whether the password verification succeeded or failed, shows the IsEncrypted flag, and reads a cell when the password is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths and passwords (adjust as needed)
            const string workbookPath = "EncryptedWorkbook.xlsx";
            const string correctPassword = "Secret123";
            const string wrongPassword = "WrongPass";

            // -----------------------------------------------------------------
            // 1. Create a sample workbook and protect it with a password.
            // -----------------------------------------------------------------
            try
            {
                var wb = new Workbook();
                var sheet = wb.Worksheets[0];
                sheet.Name = "Data";
                sheet.Cells["A1"].PutValue("Sensitive Information");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // Set encryption password
                wb.Settings.Password = correctPassword;

                // Save the encrypted workbook
                wb.Save(workbookPath);
                Console.WriteLine($"Workbook created and encrypted with password \"{correctPassword}\" at \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating encrypted workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Attempt to load the workbook without a password – should fail.
            // -----------------------------------------------------------------
            bool isEncrypted = false;
            try
            {
                var loadOptionsNoPwd = new LoadOptions(); // no password supplied
                var wbNoPwd = new Workbook(workbookPath, loadOptionsNoPwd);
                // If we reach here, the workbook was opened without a password (unlikely)
                isEncrypted = wbNoPwd.Settings.IsEncrypted;
                Console.WriteLine("Workbook opened without password (unexpected).");
            }
            catch (Exception ex)
            {
                // Expected path for an encrypted file opened without a password
                Console.WriteLine($"Failed to open without password (as expected): {ex.Message}");
                isEncrypted = true;
            }

            Console.WriteLine($"Workbook.IsEncrypted = {isEncrypted}");

            // -----------------------------------------------------------------
            // 3. Verify the correct password.
            // -----------------------------------------------------------------
            VerifyPassword(workbookPath, correctPassword, "Correct");

            // -----------------------------------------------------------------
            // 4. Verify an incorrect password.
            // -----------------------------------------------------------------
            VerifyPassword(workbookPath, wrongPassword, "Incorrect");
        }

        /// <param name="path">Path to the encrypted workbook.</param>
        /// <param name="password">Password to test.</param>
        /// <param name="label">Label used in log output (e.g., "Correct" or "Incorrect").</param>
        private static void VerifyPassword(string path, string password, string label)
        {
            try
            {
                var loadOptions = new LoadOptions { Password = password };
                var wb = new Workbook(path, loadOptions);

                // If we get here, the password was accepted.
                Console.WriteLine($"[{label} Password] Verification result: SUCCESS – password \"{password}\" is valid.");
                Console.WriteLine($"Workbook.IsEncrypted after load: {wb.Settings.IsEncrypted}");
                // Optionally read a cell to prove the workbook is usable
                var value = wb.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Sample cell value: {value}");
            }
            catch (Exception ex)
            {
                // Loading failed – password is invalid.
                Console.WriteLine($"[{label} Password] Verification result: FAILURE – password \"{password}\" is invalid.");
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
