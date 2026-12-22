using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemoApp
{
    class WorksheetProtectionDemo
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and add some data
                Worksheet protectedSheet = workbook.Worksheets[0];
                protectedSheet.Name = "ProtectedSheet";
                protectedSheet.Cells["A1"].PutValue("Header");
                protectedSheet.Cells["A2"].PutValue(123);
                protectedSheet.Cells["B2"].PutValue(456);

                // Protect the worksheet with a password.
                // The third parameter (oldPassword) is not needed here, pass null.
                protectedSheet.Protect(ProtectionType.All, "MyPassword", null);

                // Verify that the sheet is protected
                Console.WriteLine($"Is '{protectedSheet.Name}' protected? {protectedSheet.IsProtected}");

                // Attempt to modify a cell in the protected sheet (should throw an exception)
                try
                {
                    protectedSheet.Cells["A2"].PutValue(999);
                    Console.WriteLine("Modification succeeded unexpectedly.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected exception on modifying protected sheet: {ex.Message}");
                }

                // Add a new unprotected worksheet
                Worksheet unprotectedSheet = workbook.Worksheets.Add("UnprotectedSheet");

                // Copy contents from the protected sheet to the unprotected sheet
                // This copies cell values, formats, etc.
                unprotectedSheet.Cells.CopyRows(protectedSheet.Cells, 0, 0, protectedSheet.Cells.MaxDataRow + 1);
                unprotectedSheet.Cells.CopyColumns(protectedSheet.Cells, 0, 0, protectedSheet.Cells.MaxDataColumn + 1);

                // Verify that data was copied
                Console.WriteLine($"Value at A1 in unprotected sheet: {unprotectedSheet.Cells["A1"].StringValue}");
                Console.WriteLine($"Value at A2 in unprotected sheet: {unprotectedSheet.Cells["A2"].IntValue}");
                Console.WriteLine($"Value at B2 in unprotected sheet: {unprotectedSheet.Cells["B2"].IntValue}");

                // Verify that the new sheet is not protected
                Console.WriteLine($"Is '{unprotectedSheet.Name}' protected? {unprotectedSheet.IsProtected}");

                // Attempt to modify a cell in the unprotected sheet (should succeed)
                unprotectedSheet.Cells["A2"].PutValue(777);
                Console.WriteLine($"Modified value at A2 in unprotected sheet: {unprotectedSheet.Cells["A2"].IntValue}");

                // Save the workbook to a file
                string outputPath = "WorksheetProtectionDemo.xlsx";
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}