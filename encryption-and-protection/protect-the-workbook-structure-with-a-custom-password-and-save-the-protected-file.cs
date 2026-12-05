// Title: Protect Excel workbook structure with a custom password using Aspose.Cells for .NET (C#) and save as XLSX
// Common Searches: Aspose.Cells C# protect workbook structure with password example | How to set structure protection on an XLSX file using Aspose.Cells .NET | C# code to apply custom password to Excel workbook structure with Aspose.Cells | Saving a password‑protected workbook using Aspose.Cells SaveFormat.Xlsx | Workbook.Protect(ProtectionType.Structure) usage in Aspose.Cells C#
// Tags: Aspose.Cells workbook structure protection | C# custom password for Excel workbook | Workbook.Protect with ProtectionType.Structure | Save protected workbook as XLSX using Aspose.Cells | Aspose.Cells encryption and protection API

using System;
using Aspose.Cells;

// The sample creates a new workbook, adds sample data, applies structure protection with a custom password via Workbook.Protect(ProtectionType.Structure, password), and saves the protected file as an XLSX document.
class Program
{
    static void Main(string[] args)
    {
        // Path to the output file
        const string outputPath = "ProtectedWorkbook.xlsx";

        // Custom password for protecting the workbook structure
        const string password = "MySecretPassword123";

        try
        {
            // Create a new empty workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Add some sample data so the file is not empty
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);

            // Protect the workbook structure with the custom password.
            // ProtectionType.Structure protects the ability to add, delete, rename, hide, or unhide worksheets.
            workbook.Protect(ProtectionType.Structure, password);

            // Save the protected workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook structure protected with password \"{password}\" and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while protecting and saving the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
