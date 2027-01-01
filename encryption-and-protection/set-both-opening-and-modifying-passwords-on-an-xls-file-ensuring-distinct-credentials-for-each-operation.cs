using System;
using Aspose.Cells;

namespace SetExcelPasswords
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path
            const string outputPath = "ProtectedWorkbook.xls";

            // Distinct passwords
            const string openingPassword = "Open123!";
            const string modifyingPassword = "Modify456!";

            try
            {
                // 1. Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(15);

                // 2. Set the modifying password (protect workbook structure)
                workbook.Protect(ProtectionType.All, modifyingPassword);

                // 3. Set the opening password
                workbook.Settings.Password = openingPassword;

                // 4. Prepare XLS save options (no password property needed)
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    // Optional: encrypt document properties (default for XLS)
                    EncryptDocumentProperties = true
                };

                // 5. Save the workbook with the specified options
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine($"Opening password: {openingPassword}");
                Console.WriteLine($"Modifying password: {modifyingPassword}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the protected workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}