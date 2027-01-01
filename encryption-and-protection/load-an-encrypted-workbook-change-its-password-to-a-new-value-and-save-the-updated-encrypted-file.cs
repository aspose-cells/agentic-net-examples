// Title: Load an encrypted Excel workbook, change its password, and save it with a new password using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change password of an encrypted .xlsx workbook | Load password‑protected Excel file with Aspose.Cells and set a new password | Update workbook encryption password using Aspose.Cells LoadOptions in .NET | How to re‑encrypt an Excel file with a different password using Aspose.Cells | Aspose.Cells .NET example for changing workbook password
// Tags: Aspose.Cells change workbook password C# | load encrypted Excel workbook Aspose.Cells | save workbook with new encryption password Aspose.Cells | LoadOptions password property Aspose.Cells | re‑encrypt .xlsx file using Aspose.Cells .NET

using System;
using Aspose.Cells;

// The sample loads an encrypted .xlsx workbook with the current password via LoadOptions, assigns a new password to workbook.Settings.Password, and saves the file (defaulting to updated_encrypted.xlsx) encrypted with the new password.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the encrypted workbook to load
        // 1 - Current password of the workbook
        // 2 - New password to set
        // 3 - (Optional) Path for the output workbook
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <inputFile> <currentPassword> <newPassword> [outputFile]");
            return;
        }

        string inputFile = args[0];
        string currentPassword = args[1];
        string newPassword = args[2];
        string outputFile = args.Length >= 4 ? args[3] : "updated_encrypted.xlsx";

        try
        {
            // Load the encrypted workbook using the current password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            loadOptions.Password = currentPassword;

            Workbook workbook = new Workbook(inputFile, loadOptions);
            Console.WriteLine($"Workbook loaded successfully. IsEncrypted: {workbook.Settings.IsEncrypted}");

            // Change the password
            workbook.Settings.Password = newPassword;
            Console.WriteLine("Password updated in workbook settings.");

            // Save the workbook; it will be encrypted with the new password
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with new password to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
