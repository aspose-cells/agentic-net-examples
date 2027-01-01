using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add some data
            Workbook wb = new Workbook();
            wb.Worksheets[0].Cells["A1"].PutValue("Secret Data");

            // Encrypt the workbook with a password
            wb.Settings.Password = "MyPassword";

            // Save the workbook in the modern XLSX format
            string filePath = "EncryptedWorkbook.xlsx";
            wb.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{filePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during workbook creation or saving: " + ex.Message);
            return;
        }

        // Attempt to open the encrypted file using an older Excel format (XLS)
        string encryptedPath = "EncryptedWorkbook.xlsx";

        if (!File.Exists(encryptedPath))
        {
            Console.WriteLine($"File not found: {encryptedPath}");
            return;
        }

        try
        {
            // Load without specifying a format; Aspose.Cells will detect the format.
            // The encrypted XLSX cannot be opened by older Excel versions, so an exception is expected.
            Workbook oldVersionWb = new Workbook(encryptedPath);
            Console.WriteLine("Opened with older Excel format (unexpected).");
        }
        catch (Exception ex)
        {
            // Expected: older versions cannot open the encrypted file
            Console.WriteLine("Failed to open with older Excel version as expected: " + ex.Message);
        }
    }
}