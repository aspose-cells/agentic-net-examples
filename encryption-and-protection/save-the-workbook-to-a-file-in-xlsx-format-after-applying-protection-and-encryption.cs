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
            // Define output file path
            string outputFile = "ProtectedEncryptedWorkbook.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook(); // default format is Xlsx
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SensitiveData";

                // Populate a few cells with data
                sheet.Cells["A1"].PutValue("Employee ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1001);
                sheet.Cells["B2"].PutValue("John Doe");
                sheet.Cells["A3"].PutValue(1002);
                sheet.Cells["B3"].PutValue("Jane Smith");

                // -------------------------------------------------
                // 2. Apply worksheet protection with a password
                // -------------------------------------------------
                string worksheetPassword = "SheetSecret123";
                sheet.Protect(ProtectionType.All, worksheetPassword, null);

                Console.WriteLine($"Worksheet \"{sheet.Name}\" protected with password: {sheet.Protection.IsProtectedWithPassword}");

                // -------------------------------------------------
                // 3. Set workbook opening password (encryption)
                // -------------------------------------------------
                string workbookPassword = "WorkbookOpenPwd!";

                // The Password property of WorkbookSettings encrypts the file.
                workbook.Settings.Password = workbookPassword;

                // -------------------------------------------------
                // 4. Ensure output directory exists and save the workbook
                // -------------------------------------------------
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{Path.GetFullPath(outputFile)}\"");
                Console.WriteLine($"- Worksheet protection password: {worksheetPassword}");
                Console.WriteLine($"- Workbook opening password (encryption): {workbookPassword}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console; no failures are hidden
                Console.WriteLine("An error occurred while creating, protecting, or saving the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
