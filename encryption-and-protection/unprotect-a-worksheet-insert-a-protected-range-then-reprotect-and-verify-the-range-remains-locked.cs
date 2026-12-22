// Title: Unprotect a worksheet, add an AllowEditRanges protected range, re‑protect the sheet, and verify the range stays locked using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unprotect worksheet, add AllowEditRanges range with password, then protect again | verify protected range remains locked after re‑protecting sheet using Aspose.Cells .NET | Aspose.Cells example for creating a protected range after unprotecting a worksheet | how to test locked cells in a protected worksheet with Aspose.Cells C# | save workbook with protected range and worksheet password Aspose.Cells
// Tags: Aspose.Cells worksheet unprotect API C# | AllowEditRanges create protected range with password | Worksheet protect with password Aspose.Cells | Locked cell edit exception handling Aspose.Cells | Protected range password persistence verification

using System;
using Aspose.Cells;

namespace WorksheetProtectedRangeDemo
{
    // The example creates a new workbook, protects the first worksheet with a password, unprotects it, adds a single‑cell AllowEditRanges protected range named 'MyProtectedRange' with its own password, re‑protects the worksheet, attempts to edit the locked cell to confirm an exception is thrown, checks that the range password is still set, and finally saves the workbook as ProtectedRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file (adjust as needed)
            const string outputPath = "ProtectedRangeDemo.xlsx";

            // Password that will be used to protect/unprotect the worksheet
            const string sheetPassword = "SheetPwd123";

            // Password for the protected range (different from sheet password)
            const string rangePassword = "RangePwd456";

            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Fill some sample data
            cells["A1"].PutValue("Header");
            cells["A2"].PutValue("Editable");
            cells["B2"].PutValue(10);
            cells["A3"].PutValue("Locked");
            cells["B3"].PutValue(20);

            // -----------------------------------------------------------------
            // 2. Protect the worksheet initially (so we have something to unprotect)
            // -----------------------------------------------------------------
            sheet.Protect(ProtectionType.All, sheetPassword, null);
            Console.WriteLine("Worksheet initially protected.");

            // -----------------------------------------------------------------
            // 3. Unprotect the worksheet to allow adding a protected range
            // -----------------------------------------------------------------
            // Worksheet has an Unprotect method that accepts the password.
            // If the method overload without a password exists, it can be used as well.
            try
            {
                sheet.Unprotect(sheetPassword);
                Console.WriteLine("Worksheet unprotected successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to unprotect worksheet: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Insert a protected range (AllowEditRanges) and assign a password
            // -----------------------------------------------------------------
            // Define the range: cells B3 (row index 2, column index 1) to B3 (single cell)
            int rangeIndex = sheet.AllowEditRanges.Add("MyProtectedRange", 2, 1, 2, 1);
            ProtectedRange protectedRange = sheet.AllowEditRanges[rangeIndex];
            protectedRange.Password = rangePassword;
            Console.WriteLine($"Protected range '{protectedRange.Name}' added with password.");

            // -----------------------------------------------------------------
            // 5. Re‑protect the worksheet with the original password
            // -----------------------------------------------------------------
            sheet.Protect(ProtectionType.All, sheetPassword, null);
            Console.WriteLine("Worksheet re‑protected.");

            // -----------------------------------------------------------------
            // 6. Verify that the protected range remains locked
            // -----------------------------------------------------------------
            // Attempt to modify the cell inside the protected range without providing the range password.
            // Aspose.Cells throws an exception when a protected cell is edited while the worksheet is protected.
            bool rangeIsLocked = false;
            try
            {
                cells["B3"].PutValue(999); // This cell belongs to the protected range
                // If no exception is thrown, the range is not locked (which would be unexpected)
                Console.WriteLine("Unexpectedly succeeded in editing a locked cell.");
            }
            catch (Exception ex)
            {
                // Expected path – the cell is locked
                rangeIsLocked = true;
                Console.WriteLine($"Editing locked cell threw exception as expected: {ex.Message}");
            }

            // Additionally, confirm that the password property of the range is still set
            bool passwordPersisted = !string.IsNullOrEmpty(protectedRange.Password);
            Console.WriteLine($"Protected range password persisted: {passwordPersisted}");

            // Summarize verification result
            if (rangeIsLocked && passwordPersisted)
            {
                Console.WriteLine("Verification succeeded: the protected range remains locked after re‑protecting the worksheet.");
            }
            else
            {
                Console.WriteLine("Verification failed: the protected range is not correctly locked.");
            }

            // -----------------------------------------------------------------
            // 7. Save the workbook for visual inspection (optional)
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }

            // Clean up
            workbook.Dispose();
        }
    }
}
