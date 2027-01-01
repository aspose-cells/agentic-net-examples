using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the Excel file. If the file does not exist, a new workbook will be created.
        string inputPath = "input.xlsx";
        string outputPath = "protected_output.xlsx";
        string password = "MySecretPassword";

        Workbook workbook = null;

        try
        {
            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a new workbook with a default worksheet
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Add some sample data
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Price");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(1.20);
                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(0.80);

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // Get the first worksheet (or any specific worksheet you want to protect)
            Worksheet worksheet = workbook.Worksheets[0];

            // Access the protection object of the worksheet
            Protection protection = worksheet.Protection;

            // Enable formatting cells while the sheet is protected
            protection.AllowFormattingCell = true;

            // Optionally, you can enable/disable other actions here, e.g.:
            // protection.AllowFormattingRow = false;
            // protection.AllowInsertingRow = false;

            // Protect the worksheet with a password.
            // Use ProtectionType.All to apply all protection options.
            // The third parameter (oldPassword) is null because the sheet is not yet protected.
            worksheet.Protect(ProtectionType.All, password, null);

            // Save the protected workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Worksheet protected and saved to \"{outputPath}\" with password \"{password}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
        finally
        {
            // Ensure resources are released
            workbook?.Dispose();
        }
    }
}