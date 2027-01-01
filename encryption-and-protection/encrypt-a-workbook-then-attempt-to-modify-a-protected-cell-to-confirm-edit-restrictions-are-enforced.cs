// Title: Encrypt an Excel workbook with a file password and verify worksheet protection blocks edits to a locked cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# encrypt workbook with password and protect worksheet then test locked cell edit | load password protected xlsx with Aspose.Cells and attempt to modify a locked cell | how to enforce worksheet protection on an encrypted Excel file using Aspose.Cells .NET | C# example for file‑level encryption and cell‑level protection with Aspose.Cells | verify that a protected cell cannot be changed after opening an encrypted workbook in Aspose.Cells
// Tags: file-level password encryption Aspose.Cells | worksheet protection with locked cells Aspose.Cells | loading password‑protected XLSX Aspose.Cells | modifying a protected cell without unprotecting Aspose.Cells | saving encrypted workbook after edit attempt Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, locks cell A1, applies worksheet protection, encrypts the file with an opening password, reloads the encrypted workbook using the password, attempts to change the locked cell without unprotecting, reports whether the edit was blocked, and saves the workbook again while preserving the encryption.
class Program
{
    static void Main()
    {
        // File paths
        const string encryptedFile = "EncryptedProtectedWorkbook.xlsx";
        const string modifiedAttemptFile = "ModifiedAttempt.xlsx";

        // Passwords
        const string filePassword = "filepwd";
        const string sheetPassword = "sheetpwd";

        // -----------------------------------------------------------------
        // 1. Create a workbook, add data and protect a worksheet (cell lock)
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "DataSheet";

        // Put an initial value into A1
        sheet.Cells["A1"].PutValue("Original Value");

        // Lock the cell (default is locked, but we set explicitly for clarity)
        var style = sheet.Cells["A1"].GetStyle();
        style.IsLocked = true;
        sheet.Cells["A1"].SetStyle(style);

        // Protect the entire worksheet with a password (all protection types)
        sheet.Protect(ProtectionType.All, sheetPassword, null);

        // -------------------------------------------------
        // 2. Encrypt the workbook (file‑level password)
        // -------------------------------------------------
        workbook.Settings.Password = filePassword; // set opening password
        try
        {
            workbook.Save(encryptedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved and encrypted as \"{encryptedFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save encrypted workbook: {ex.Message}");
            return;
        }

        // -------------------------------------------------
        // 3. Load the encrypted workbook (using the file password)
        // -------------------------------------------------
        if (!File.Exists(encryptedFile))
        {
            Console.WriteLine($"File not found: {encryptedFile}");
            return;
        }

        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = filePassword
        };

        Workbook loadedWorkbook;
        try
        {
            loadedWorkbook = new Workbook(encryptedFile, loadOptions);
            Console.WriteLine("Encrypted workbook loaded successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load encrypted workbook: {ex.Message}");
            return;
        }

        Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

        // -------------------------------------------------
        // 4. Attempt to modify the protected cell without unprotecting
        // -------------------------------------------------
        bool modificationSucceeded = false;
        try
        {
            // This line should be blocked by the worksheet protection.
            loadedSheet.Cells["A1"].PutValue("Attempted Modification");
            modificationSucceeded = true;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception while modifying protected cell: {ex.Message}");
        }

        // -------------------------------------------------
        // 5. Report the result of the modification attempt
        // -------------------------------------------------
        if (modificationSucceeded)
        {
            Console.WriteLine("Modification call succeeded, but the worksheet is still protected.");
        }
        else
        {
            Console.WriteLine("Modification was blocked by worksheet protection.");
        }

        // Verify the actual cell value after the attempt
        string cellValue = loadedSheet.Cells["A1"].StringValue;
        Console.WriteLine($"Current value in A1: \"{cellValue}\"");

        // -------------------------------------------------
        // 6. Save the workbook after the attempt (still encrypted)
        // -------------------------------------------------
        // Re‑apply the file password before saving
        loadedWorkbook.Settings.Password = filePassword;
        try
        {
            loadedWorkbook.Save(modifiedAttemptFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook after modification attempt saved as \"{modifiedAttemptFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook after modification attempt: {ex.Message}");
        }

        // -------------------------------------------------
        // 7. Clean‑up message
        // -------------------------------------------------
        Console.WriteLine("Demo completed. The protected cell value should remain unchanged if protection is enforced.");
    }
}
