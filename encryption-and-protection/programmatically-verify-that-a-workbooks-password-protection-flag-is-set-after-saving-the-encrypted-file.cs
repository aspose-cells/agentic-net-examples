// Title: How to verify the IsEncrypted flag of a password‑protected Excel workbook saved with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells check workbook IsEncrypted after saving with password | load encrypted Excel file without password to read IsEncrypted property using Aspose.Cells | verify password protection flag of a saved workbook in Aspose.Cells .NET | Aspose.Cells determine if workbook is encrypted before opening with password | sample code to confirm workbook encryption status after Save in C#
// Tags: Aspose.Cells workbook encryption verification | C# check IsEncrypted property Aspose.Cells | load encrypted Excel metadata without password Aspose.Cells | password protected workbook validation .NET | verify workbook protection flag Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookPasswordVerification
{
    // The example creates a workbook, sets a password via Settings.Password, saves it as an encrypted XLSX, reloads the file without providing a password to confirm Settings.IsEncrypted is true, and finally opens it with the correct password to ensure the original data remains intact.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the test files
            string encryptedFilePath = "encrypted_workbook.xlsx";

            // Step 1: Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Sensitive Data");
            sheet.Cells["B2"].PutValue(DateTime.Now);

            // Step 2: Set a password to encrypt the workbook
            const string password = "MySecretPassword123!";
            workbook.Settings.Password = password;

            // Optional: protect the workbook structure/windows as well
            // workbook.Protect(ProtectionType.Structure | ProtectionType.Windows, password);

            // Step 3: Save the encrypted workbook to disk
            try
            {
                workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved and encrypted at: {encryptedFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving encrypted workbook: {ex.Message}");
                return;
            }

            // Step 4: Load the saved file **without** providing a password.
            // This should succeed in loading the file metadata, but IsEncrypted must be true.
            Workbook loadedWithoutPassword;
            try
            {
                loadedWithoutPassword = new Workbook(encryptedFilePath);
                Console.WriteLine("Workbook loaded without providing a password (metadata only).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook without password: {ex.Message}");
                return;
            }

            // Step 5: Verify that the IsEncrypted flag is set
            bool isEncrypted = loadedWithoutPassword.Settings.IsEncrypted;
            Console.WriteLine($"IsEncrypted flag after loading without password: {isEncrypted}");

            if (!isEncrypted)
            {
                Console.WriteLine("ERROR: The workbook does not report as encrypted after saving with a password.");
            }

            // Step 6: Attempt to open the workbook with the correct password
            LoadOptions loadWithPassword = new LoadOptions { Password = password };
            Workbook loadedWithPassword;
            try
            {
                loadedWithPassword = new Workbook(encryptedFilePath, loadWithPassword);
                Console.WriteLine("Workbook successfully opened with the correct password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open workbook with password: {ex.Message}");
                return;
            }

            // Step 7: Verify that the data inside the workbook is intact
            string cellValue = loadedWithPassword.Worksheets[0].Cells["A1"].StringValue;
            Console.WriteLine($"Cell A1 value after decryption: \"{cellValue}\"");

            // Clean up
            workbook.Dispose();
            loadedWithoutPassword.Dispose();
            loadedWithPassword.Dispose();

            Console.WriteLine("Password protection verification completed.");
        }
    }
}
