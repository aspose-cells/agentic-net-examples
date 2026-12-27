using System;
using Aspose.Cells;

namespace UnprotectWorksheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            const string protectedFile = "protected.xlsx";
            const string unprotectedFile = "unprotected.xlsx";
            const string password = "Secret123";

            // ------------------------------------------------------------
            // 1. Create a workbook, add some data and protect the first sheet
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate a few cells
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);

            // Protect the worksheet with a password (all protection types)
            sheet.Protect(ProtectionType.All, password, null);
            Console.WriteLine($"Worksheet protected: {sheet.IsProtected}");

            // Save the protected workbook
            workbook.Save(protectedFile);
            Console.WriteLine($"Protected workbook saved as '{protectedFile}'.");

            // ------------------------------------------------------------
            // 2. Load the protected workbook and verify it is indeed protected
            // ------------------------------------------------------------
            Workbook loadedWorkbook = new Workbook(protectedFile);
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
            Console.WriteLine($"Loaded worksheet protected: {loadedSheet.IsProtected}");
            Console.WriteLine($"Is protected with password: {loadedSheet.Protection.IsProtectedWithPassword}");

            // ------------------------------------------------------------
            // 3. Unprotect the worksheet using the correct password
            // ------------------------------------------------------------
            try
            {
                loadedSheet.Unprotect(password);
                Console.WriteLine("Worksheet successfully unprotected with the correct password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to unprotect worksheet: {ex.Message}");
                return;
            }

            // Verify that the worksheet is no longer protected
            Console.WriteLine($"Worksheet protected after unprotect call: {loadedSheet.IsProtected}");

            // ------------------------------------------------------------
            // 4. Attempt to edit a cell to confirm editing is now permitted
            // ------------------------------------------------------------
            try
            {
                loadedSheet.Cells["B2"].PutValue(20); // Change quantity of Apples
                Console.WriteLine("Cell edit succeeded after unprotecting.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Cell edit failed: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 5. Save the unprotected workbook
            // ------------------------------------------------------------
            loadedWorkbook.Save(unprotectedFile);
            Console.WriteLine($"Unprotected workbook saved as '{unprotectedFile}'.");
        }
    }
}