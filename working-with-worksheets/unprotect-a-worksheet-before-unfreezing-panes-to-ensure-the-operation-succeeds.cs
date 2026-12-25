using System;
using Aspose.Cells;

namespace AsposeCellsWorksheetUnprotectAndUnfreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "UnprotectAndUnfreezeDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // 2. Populate some sample data (optional, just to have content)
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(2.5);
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["B3"].PutValue(1.8);
                worksheet.Cells["A4"].PutValue("Total:");
                worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // 3. Freeze panes at cell C3 (row index 2, column index 2)
                worksheet.FreezePanes("C3", 2, 2);
                Console.WriteLine("Panes frozen at C3.");

                // 4. Protect the worksheet with a password
                const string password = "SecretPwd123";
                worksheet.Protect(ProtectionType.All, password, null);
                Console.WriteLine($"Worksheet protected with password: {password}");

                // 5. Attempt to unfreeze panes while still protected (will throw)
                try
                {
                    worksheet.UnFreezePanes();
                    Console.WriteLine("Unexpected success: UnFreezePanes succeeded while worksheet was protected.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected failure when unfreezing protected sheet: {ex.Message}");
                }

                // 6. Unprotect the worksheet using the correct password
                worksheet.Unprotect(password);
                Console.WriteLine("Worksheet successfully unprotected.");

                // 7. Now unfreeze the panes – this should succeed
                worksheet.UnFreezePanes();
                Console.WriteLine("Panes successfully unfrozen.");

                // 8. Verify that panes are indeed unfrozen
                int frozenRow, frozenColumn, frozenRows, frozenColumns;
                worksheet.GetFreezedPanes(out frozenRow, out frozenColumn, out frozenRows, out frozenColumns);
                Console.WriteLine($"After UnFreezePanes - Row: {frozenRow}, Column: {frozenColumn}, Rows: {frozenRows}, Columns: {frozenColumns}");

                // 9. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception e)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(e.ToString());
            }
        }
    }
}