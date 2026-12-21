// Title: Remove the modify (write‑protect) password from an Excel workbook while preserving the opening password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove write‑protect password but keep open password | clear modify password from protected.xlsx without changing opening password Aspose.Cells | load workbook with opening password and delete password to modify using Aspose.Cells .NET | remove workbook modify password programmatically in C# Aspose.Cells | preserve Excel file open password while disabling write protection with Aspose.Cells
// Tags: Aspose.Cells remove modify password | Aspose.Cells write protection clearance | C# load password‑protected Excel workbook | preserve opening password Aspose.Cells | clear workbook modify password .NET

using System;
using Aspose.Cells;

// The example loads an Excel workbook using the opening password via LoadOptions, checks for write‑protection (modify password), clears that password and the read‑only recommendation flag, and saves the file so the modify password is removed while the original opening password remains intact.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the input workbook (e.g., "protected.xlsx")
        // 1 - Password required to open the workbook (opening password)
        // 2 - Path for the output workbook (e.g., "unprotected_modify.xlsx")
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <inputFile> <openPassword> <outputFile>");
            return;
        }

        string inputPath = args[0];
        string openingPassword = args[1];
        string outputPath = args[2];

        try
        {
            // Load the workbook using the opening password.
            // LoadOptions.Password is used for workbooks that are protected with a password to open.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            loadOptions.Password = openingPassword;

            Workbook workbook = new Workbook(inputPath, loadOptions);
            Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

            // Access the write‑protection settings (password to modify).
            WriteProtection writeProtection = workbook.Settings.WriteProtection;

            if (writeProtection.IsWriteProtected)
            {
                Console.WriteLine("Workbook is write‑protected (has a \"password to modify\"). Removing it...");

                // Clear the modify password. Setting it to null or an empty string removes the protection.
                writeProtection.Password = null;               // Remove the password
                writeProtection.RecommendReadOnly = false;     // Optional: clear the "Read‑only recommended" flag

                // After clearing the password, IsWriteProtected becomes false.
                Console.WriteLine("Modify password removed.");
            }
            else
            {
                Console.WriteLine("Workbook does not have a modify password. No action needed.");
            }

            // Save the workbook. The opening password remains intact because we never altered the workbook's protection.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved without modify password to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
