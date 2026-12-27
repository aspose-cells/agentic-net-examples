// Title: How to protect an Excel workbook’s structure with a password using Aspose.Cells for .NET and verify the protection in C#
// Common Searches: C# code to lock Excel workbook structure with a password using Aspose.Cells | how to test that adding or removing worksheets is blocked after protecting workbook structure in Aspose.Cells | remove password protection from an Excel workbook structure with Aspose.Cells .NET | sample program for protecting and then unprotecting workbook structure in Aspose.Cells
// Tags: protect workbook structure Aspose.Cells C# | verify worksheet protection Aspose.Cells | unprotect workbook structure password Aspose.Cells | prevent adding removing worksheets Aspose.Cells | excel workbook structure protection .NET

using System;
using Aspose.Cells;

namespace ProtectWorkbookStructureDemo
{
    // The example creates a new Excel workbook, fills a worksheet with sample data, applies structure protection with a password via workbook.Protect(ProtectionType.Structure, password), and saves the file. It then attempts to add and remove worksheets, which throw exceptions confirming the protection. After calling workbook.Unprotect(password), worksheet addition and removal succeed, and the final unprotected workbook is saved.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths where the workbooks will be saved
                string protectedPath = "ProtectedStructure.xlsx";
                string unprotectedPath = "UnprotectedWorkbook.xlsx";

                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "DataSheet";
                sheet1.Cells["A1"].PutValue("Item");
                sheet1.Cells["B1"].PutValue("Quantity");
                sheet1.Cells["A2"].PutValue("Apple");
                sheet1.Cells["B2"].PutValue(10);
                sheet1.Cells["A3"].PutValue("Orange");
                sheet1.Cells["B3"].PutValue(20);

                // Protect the workbook structure with a password.
                // This prevents adding, removing, or renaming worksheets.
                string password = "MySecretPwd";
                workbook.Protect(ProtectionType.Structure, password);

                // Save the protected workbook
                workbook.Save(protectedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{protectedPath}' with structure protection.");

                // Attempt to add a new worksheet – should fail
                try
                {
                    workbook.Worksheets.Add("NewSheet");
                    Console.WriteLine("ERROR: Worksheet was added despite protection.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Expected failure when adding worksheet: " + ex.Message);
                }

                // Attempt to remove an existing worksheet – should fail
                try
                {
                    workbook.Worksheets.RemoveAt(0);
                    Console.WriteLine("ERROR: Worksheet was removed despite protection.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Expected failure when removing worksheet: " + ex.Message);
                }

                // Unprotect the workbook using the same password
                workbook.Unprotect(password);
                Console.WriteLine("Workbook unprotected.");

                // Now adding and removing worksheets should succeed
                try
                {
                    Worksheet newSheet = workbook.Worksheets.Add("NewSheetAfterUnprotect");
                    Console.WriteLine($"Worksheet added successfully: {newSheet.Name}.");

                    workbook.Worksheets.RemoveAt(0);
                    Console.WriteLine("First worksheet removed successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unexpected error after unprotect: " + ex.Message);
                }

                // Save the final unprotected workbook
                workbook.Save(unprotectedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Final workbook saved as '{unprotectedPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred: " + ex.Message);
            }
        }
    }
}
