using System;
using Aspose.Cells;

namespace AsposeCellsProtectedEditDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "ProtectedEditDemo.xlsx";

            // 1. Create a new workbook and add some initial data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate a few cells
            sheet.Cells["A1"].PutValue("Original");
            sheet.Cells["B1"].PutValue(123);
            sheet.Cells["A2"].PutValue("Another");
            sheet.Cells["B2"].PutValue(456);

            // 2. Protect the worksheet with a password
            const string password = "SecretPwd";
            sheet.Protect(ProtectionType.All, password, null);
            Console.WriteLine($"Worksheet protected: {sheet.IsProtected}");

            // 3. Attempt to edit a cell without unprotecting
            try
            {
                sheet.Cells["A1"].PutValue("AttemptedChange");
                Console.WriteLine("Cell edit succeeded unexpectedly (worksheet protection may be ignored).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to edit cell without password: {ex.Message}");
            }

            // 4. Attempt to unprotect the worksheet without providing a password
            try
            {
                sheet.Unprotect(); // This should throw because a password is set
                Console.WriteLine("Worksheet unprotected without password (unexpected).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error unprotecting without password: {ex.Message}");
            }

            // 5. Verify that the worksheet is still protected
            Console.WriteLine($"Worksheet still protected after failed unprotect attempt: {sheet.IsProtected}");

            // 6. Save the workbook (the protection state is preserved)
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}