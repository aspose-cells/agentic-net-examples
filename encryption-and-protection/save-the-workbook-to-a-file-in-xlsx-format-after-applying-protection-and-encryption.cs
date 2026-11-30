// Title: Create and save an XLSX workbook with worksheet protection and file encryption using Aspose.Cells for .NET (C#)
// Common Searches: how to protect an Excel worksheet and add an opening password with Aspose.Cells in C# | Aspose.Cells C# code to encrypt an XLSX file while protecting a sheet | saving a workbook as .xlsx with worksheet protection and file encryption using Aspose.Cells | set worksheet protection type all and workbook password Aspose.Cells example | create Excel file with sheet password and encrypted workbook using Aspose.Cells API
// Tags: Aspose.Cells sheet protection API | Aspose.Cells workbook opening password | Aspose.Cells export encrypted XLSX | C# set protection type all for sheet | Aspose.Cells SaveFormat.Xlsx usage

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsProtectionAndEncryption
{
    // The example creates a new Workbook, adds sample data to a worksheet named "SensitiveData", applies full worksheet protection with a password, sets a workbook opening password to encrypt the file, ensures the output directory exists, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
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
                // Any exception will be printed to the console; no failures are hidden
                Console.WriteLine("An error occurred while creating, protecting, or saving the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
