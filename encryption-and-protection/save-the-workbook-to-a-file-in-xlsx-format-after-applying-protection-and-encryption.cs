// Title: Protect a worksheet and encrypt an Excel workbook when saving as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells protect worksheet with password and encrypt workbook to XLSX | How to set an open password for an XLSX file using Aspose.Cells .NET | Save an encrypted Excel file with worksheet protection using OoxmlSaveOptions in C# | Aspose.Cells example for workbook encryption and sheet protection in .NET
// Tags: worksheet protection with Aspose.Cells C# | XLSX workbook encryption OoxmlSaveOptions | set workbook open password Aspose.Cells | save encrypted Excel file .NET | protect sheet and encrypt workbook example | Aspose.Cells password protected XLSX

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsProtectionAndEncryption
{
    // The sample creates a new workbook, fills it with data, applies password protection to the first worksheet, sets an opening password for the workbook, and saves the file as an encrypted XLSX using OoxmlSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate cells with sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);

                // -----------------------------------------------------------------
                // 2. Apply worksheet protection with a password.
                // -----------------------------------------------------------------
                sheet.Protect(ProtectionType.All, "SheetPassword123", null);

                // -----------------------------------------------------------------
                // 3. Prepare encryption options for the workbook (XLSX password protection).
                // -----------------------------------------------------------------
                // Set the password required to open the workbook.
                workbook.Settings.Password = "WorkbookOpenPwd!@#";

                // Create save options for XLSX format.
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 4. Save the workbook to an XLSX file using the encryption options.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ProtectedEncryptedWorkbook.xlsx");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
                Console.WriteLine(" - Worksheet is protected with password: SheetPassword123");
                Console.WriteLine(" - Workbook is encrypted; opening password: WorkbookOpenPwd!@#");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
