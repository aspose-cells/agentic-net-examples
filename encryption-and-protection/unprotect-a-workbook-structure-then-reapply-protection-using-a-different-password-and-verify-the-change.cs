// Title: Unprotect an Excel workbook's structure and re‑protect it with a new password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove workbook structure protection and set a new password | change Excel workbook structure password programmatically with Aspose.Cells | verify workbook protection type after loading with Aspose.Cells .NET | how to re‑apply workbook structure protection using a different password in C#
// Tags: Aspose.Cells workbook structure unprotect C# | Aspose.Cells protect workbook with password .NET | Aspose.Cells verify protection type after load | Aspose.Cells reapply structure protection new password | Aspose.Cells workbook protection workflow C#

using System;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The example creates an Excel workbook, protects its structure with an initial password, saves and reloads it, confirms the protection, unprotects using the old password, then re‑applies structure protection with a new password and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string initialFile = "protected_workbook.xlsx";
            string finalFile = "reprotected_workbook.xlsx";

            // Passwords
            string oldPassword = "oldPass123";
            string newPassword = "newPass456";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);

                // -------------------------------------------------
                // 2. Protect the workbook structure with the old password
                // -------------------------------------------------
                workbook.Protect(ProtectionType.Structure, oldPassword);
                Console.WriteLine("Workbook protected with structure using password: " + oldPassword);

                // Save the protected workbook
                workbook.Save(initialFile);
                Console.WriteLine($"Workbook saved to '{initialFile}'.");

                // -------------------------------------------------
                // 3. Load the workbook back and verify protection
                // -------------------------------------------------
                Workbook loadedWorkbook = new Workbook(initialFile);

                bool isProtected = loadedWorkbook.IsWorkbookProtectedWithPassword;
                ProtectionType currentProtection = loadedWorkbook.Settings.ProtectionType;

                Console.WriteLine($"After loading: IsProtected = {isProtected}, ProtectionType = {currentProtection}");

                if (!isProtected || currentProtection != ProtectionType.Structure)
                {
                    Console.WriteLine("Initial protection verification failed.");
                    return;
                }

                // -------------------------------------------------
                // 4. Unprotect using the old password
                // -------------------------------------------------
                loadedWorkbook.Unprotect(oldPassword);
                Console.WriteLine("Workbook unprotected using old password.");

                // Verify unprotected state
                Console.WriteLine($"After unprotect: IsProtected = {loadedWorkbook.IsWorkbookProtectedWithPassword}");

                // -------------------------------------------------
                // 5. Re‑apply protection with a new password
                // -------------------------------------------------
                loadedWorkbook.Protect(ProtectionType.Structure, newPassword);
                Console.WriteLine("Workbook re‑protected with new password: " + newPassword);

                // Verify new protection
                Console.WriteLine($"After re‑protect: IsProtected = {loadedWorkbook.IsWorkbookProtectedWithPassword}, ProtectionType = {loadedWorkbook.Settings.ProtectionType}");

                // -------------------------------------------------
                // 6. Save the re‑protected workbook
                // -------------------------------------------------
                loadedWorkbook.Save(finalFile);
                Console.WriteLine($"Re‑protected workbook saved to '{finalFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
