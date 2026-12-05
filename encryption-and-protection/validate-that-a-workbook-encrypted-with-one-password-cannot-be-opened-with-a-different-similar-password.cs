// Title: Verify that an Aspose.Cells encrypted workbook cannot be opened with a wrong password in C#
// Common Searches: how to confirm that a password‑protected Excel file fails to open with an incorrect password using Aspose.Cells C# | Aspose.Cells C# load encrypted workbook with wrong password throws exception | test workbook encryption password mismatch Aspose.Cells example | validate workbook protection by attempting to open with a similar but incorrect password in C# | LoadOptions password error handling for encrypted XLSX in Aspose.Cells
// Tags: Aspose.Cells workbook password protection validation | load encrypted XLSX with incorrect password using LoadOptions | C# exception handling for wrong workbook password | verify workbook encryption mismatch Aspose.Cells | encrypted Excel file access failure Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

// The example creates an XLSX workbook, encrypts it with a password via Aspose.Cells, then attempts to open it with the correct password, a similar wrong password, and without any password, showing that only the correct password succeeds while the other attempts raise exceptions.
class Program
{
    static void Main()
    {
        // Define passwords
        const string correctPassword = "Secret123";
        const string wrongPassword = "Secret124";

        // Create a temporary file path for the encrypted workbook
        string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsDemo");
        Directory.CreateDirectory(tempFolder);
        string encryptedFilePath = Path.Combine(tempFolder, "encrypted_workbook.xlsx");

        // -----------------------------------------------------------------
        // Step 1: Create a workbook, add some data, and encrypt it with a password
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "Demo";
        sheet.Cells["A1"].PutValue("Sensitive Data");
        sheet.Cells["A2"].PutValue(DateTime.Now);

        // Set the workbook password (encryption)
        workbook.Settings.Password = correctPassword;

        // Save the encrypted workbook
        workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
        Console.WriteLine($"Encrypted workbook saved to: {encryptedFilePath}");

        // -----------------------------------------------------------------
        // Step 2: Open the workbook with the correct password – should succeed
        // -----------------------------------------------------------------
        try
        {
            LoadOptions loadOptionsCorrect = new LoadOptions { Password = correctPassword };
            Workbook openedCorrect = new Workbook(encryptedFilePath, loadOptionsCorrect);
            Console.WriteLine("Opened workbook with correct password successfully.");
            Console.WriteLine($"Cell A1 value: {openedCorrect.Worksheets[0].Cells["A1"].StringValue}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to open with correct password: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // Step 3: Attempt to open the workbook with a wrong (similar) password – should fail
        // -----------------------------------------------------------------
        try
        {
            LoadOptions loadOptionsWrong = new LoadOptions { Password = wrongPassword };
            Workbook openedWrong = new Workbook(encryptedFilePath, loadOptionsWrong);
            // If we reach this line, the library did not reject the wrong password (unexpected)
            Console.WriteLine("ERROR: Workbook opened with wrong password, which should not happen.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("As expected, opening with wrong password failed:");
            Console.WriteLine($"  Exception: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // Step 4: Attempt to open the workbook without providing any password – should also fail
        // -----------------------------------------------------------------
        try
        {
            Workbook openedNoPassword = new Workbook(encryptedFilePath);
            // If we reach this line, the library ignored the missing password (unexpected)
            Console.WriteLine("ERROR: Workbook opened without password, which should not happen.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("As expected, opening without password failed:");
            Console.WriteLine($"  Exception: {ex.Message}");
        }

        // Clean up (optional)
        // File.Delete(encryptedFilePath);
        // Directory.Delete(tempFolder, true);
    }
}
