using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string originalFile = "EncryptedWorkbook.xlsx";
            const string newFile = "EncryptedWorkbook_NewPassword.xlsx";
            const string oldPassword = "oldPassword";
            const string newPassword = "newPassword";

            // ------------------- Create and encrypt workbook -------------------
            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            workbook.Worksheets[0].Cells["A1"].PutValue("Sample Data");

            // Set the initial password for opening the file
            workbook.Settings.Password = oldPassword;

            // Save the encrypted workbook
            workbook.Save(originalFile);

            // ------------------- Change password without exposing content -------------------
            // Verify the file exists before attempting to change its password
            if (!File.Exists(originalFile))
                throw new FileNotFoundException($"The file '{originalFile}' was not found.");

            // Load the workbook with the old password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = oldPassword };
            Workbook loadedWorkbook = new Workbook(originalFile, loadOptions);

            // Set the new password; saving will re‑encrypt the file with the new password
            loadedWorkbook.Settings.Password = newPassword;

            // Save the workbook with the new password (overwrites original)
            loadedWorkbook.Save(originalFile);

            // Optionally, save a copy with a different name
            loadedWorkbook.Save(newFile);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}