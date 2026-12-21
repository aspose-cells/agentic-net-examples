// Title: C# example: encrypt an ODS workbook with a password and verify the password prompt using Aspose.Cells
// Common Searches: c# encrypt ods file with Aspose.Cells and require password on open | how to load a password‑protected ODS workbook using LoadOptions in Aspose.Cells | catch CellsException when opening an encrypted ODS workbook in .NET | verify workbook.IsEncrypted after saving ODS with a password in C# | set Workbook.Settings.Password before saving ODS with Aspose.Cells
// Tags: encrypt ODS workbook Aspose.Cells | open password‑protected ODS with LoadOptions | Workbook.Settings.Password usage | Workbook.Settings.IsEncrypted verification | handle CellsException for encrypted ODS

using System;
using Aspose.Cells;

// The sample creates a simple workbook, assigns a password via Workbook.Settings.Password, and saves it as an ODS file. It then attempts to open the file without a password to demonstrate the expected CellsException, and finally opens the file with the correct password using LoadOptions, confirming the IsEncrypted flag and reading back the original cell values.
class Program
{
    static void Main()
    {
        // Path for the encrypted ODS file
        const string encryptedFile = "EncryptedWorkbook.ods";
        const string password = "Secret123";

        // -----------------------------------------------------------------
        // 1. Create a simple workbook and add some data
        // -----------------------------------------------------------------
        Workbook wb = new Workbook();
        Worksheet sheet = wb.Worksheets[0];
        sheet.Name = "Demo";
        sheet.Cells["A1"].PutValue("Hello");
        sheet.Cells["B1"].PutValue("World");
        sheet.Cells["A2"].PutValue(DateTime.Now);

        // -----------------------------------------------------------------
        // 2. Encrypt the workbook with a password
        // -----------------------------------------------------------------
        wb.Settings.Password = password; // This sets the file‑level password (required to open)
        wb.Save(encryptedFile, SaveFormat.Ods);
        Console.WriteLine($"Workbook saved as encrypted ODS: {encryptedFile}");

        // -----------------------------------------------------------------
        // 3. Attempt to open the encrypted file **without** providing a password
        //    Expect an exception that indicates a password is required.
        // -----------------------------------------------------------------
        try
        {
            Workbook withoutPwd = new Workbook(encryptedFile);
            // If we reach this line, the file was opened without a password,
            // which means encryption did not work as expected.
            Console.WriteLine("ERROR: Workbook opened without a password – encryption failed.");
        }
        catch (CellsException ex)
        {
            // Aspose.Cells throws CellsException with a specific error code for password protection.
            Console.WriteLine("Expected exception when opening without password:");
            Console.WriteLine($"Message: {ex.Message}");
        }
        catch (Exception ex)
        {
            // Any other unexpected exception
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 4. Open the encrypted workbook **with** the correct password
        // -----------------------------------------------------------------
        LoadOptions loadOpts = new LoadOptions
        {
            Password = password
        };

        try
        {
            Workbook withPwd = new Workbook(encryptedFile, loadOpts);
            Console.WriteLine("Workbook opened successfully with the correct password.");

            // Verify that the workbook reports itself as encrypted
            bool isEncrypted = withPwd.Settings.IsEncrypted;
            Console.WriteLine($"IsEncrypted property after loading: {isEncrypted}");

            // Verify that the data we wrote earlier is present
            string cellA1 = withPwd.Worksheets[0].Cells["A1"].StringValue;
            string cellB1 = withPwd.Worksheets[0].Cells["B1"].StringValue;
            Console.WriteLine($"Cell A1: {cellA1}");
            Console.WriteLine($"Cell B1: {cellB1}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to open encrypted workbook with password: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 5. Clean up (optional)
        // -----------------------------------------------------------------
        // If you want to delete the file after the demo, uncomment the line below:
        // System.IO.File.Delete(encryptedFile);
    }
}
