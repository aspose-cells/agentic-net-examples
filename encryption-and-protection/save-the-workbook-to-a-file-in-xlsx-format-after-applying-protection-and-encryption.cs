// Title: Save an Aspose.Cells workbook as XLSX with worksheet protection and file encryption using C#
// Common Searches: asp.net c# protect worksheet and set opening password with Aspose.Cells before saving as xlsx | c# Aspose.Cells encrypt Excel file with file password and protect sheet | how to apply worksheet protection and workbook encryption using Aspose.Cells SaveFormat.Xlsx | save a protected and encrypted workbook with Aspose.Cells in a .NET application | set worksheet password and file opening password with Aspose.Cells API C# example
// Tags: worksheet protection Aspose.Cells C# | workbook encryption Aspose.Cells Xlsx | save workbook with password Aspose.Cells .NET | protect sheet and encrypt file Aspose.Cells | Aspose.Cells SaveFormat.Xlsx encryption

using System;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsProtectionAndEncryption
{
    // The example creates a new workbook, adds sample data, applies worksheet protection with a password, sets a file opening password for encryption, and saves the workbook as an XLSX file using Aspose.Cells in C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path
            const string outputPath = "ProtectedEncryptedWorkbook.xlsx";

            // Passwords
            const string worksheetPassword = "SheetPass123";
            const string filePassword = "FilePass456";

            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // 2. Populate sample data
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(50);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(30);

                // 3. Protect the worksheet with a password
                sheet.Protection.AllowSelectingLockedCell = true;
                sheet.Protection.AllowSelectingUnlockedCell = true;
                sheet.Protection.Password = worksheetPassword;
                sheet.Protect(ProtectionType.All, worksheetPassword, null);

                // 4. Encrypt the workbook (set password required to open the file)
                workbook.Settings.Password = filePassword;

                // 5. Save the workbook in XLSX format
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
                Console.WriteLine($"Worksheet is protected with password: '{worksheetPassword}'.");
                Console.WriteLine($"File is encrypted with password: '{filePassword}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred while creating, protecting, or saving the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
