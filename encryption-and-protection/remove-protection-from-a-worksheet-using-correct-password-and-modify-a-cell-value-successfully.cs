using System;
using Aspose.Cells;

namespace AsposeCellsWorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define the password that will be used to protect and later unprotect the worksheet
            const string worksheetPassword = "SecurePass123";

            // Path for the output workbook
            const string outputPath = "UnprotectedAndModified.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();                     // uses default Xlsx format
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Put an initial value into a cell so we can see the change later
                worksheet.Cells["A1"].PutValue("Original Value");

                // ------------------------------------------------------------
                // 2. Protect the worksheet with a password
                // ------------------------------------------------------------
                worksheet.Protect(ProtectionType.All, worksheetPassword, null);
                Console.WriteLine($"Worksheet protected: {worksheet.IsProtected}");

                // ------------------------------------------------------------
                // 3. Attempt to modify a cell while still protected (should fail)
                // ------------------------------------------------------------
                try
                {
                    worksheet.Cells["A1"].PutValue("Attempted Change");
                    Console.WriteLine("Unexpectedly succeeded in modifying a protected cell.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected failure when modifying protected cell: {ex.Message}");
                }

                // ------------------------------------------------------------
                // 4. Unprotect the worksheet using the correct password
                // ------------------------------------------------------------
                worksheet.Unprotect(worksheetPassword);
                Console.WriteLine($"Worksheet protected after unprotect call: {worksheet.IsProtected}");

                // ------------------------------------------------------------
                // 5. Modify the cell now that the worksheet is unprotected
                // ------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("New Value After Unprotect");
                Console.WriteLine("Cell A1 successfully updated after unprotect.");

                // ------------------------------------------------------------
                // 6. Save the workbook to verify the changes
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception e)
            {
                // Any unexpected exception will be reported here
                Console.WriteLine($"An error occurred: {e.Message}");
                Console.WriteLine(e.StackTrace);
            }
        }
    }
}