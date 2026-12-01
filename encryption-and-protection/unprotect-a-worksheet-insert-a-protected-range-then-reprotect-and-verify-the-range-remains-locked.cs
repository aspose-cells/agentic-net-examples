// Title: How to unprotect an Excel worksheet, add a password‑protected allow‑edit range, and re‑protect it using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unprotect worksheet then add allow‑edit range with its own password | C# code to protect specific cells in an Excel sheet using Aspose.Cells allow‑edit ranges | verify that a protected range password persists after re‑protecting a worksheet with Aspose.Cells | add password‑protected range to a protected worksheet using Aspose.Cells .NET | how to test that a protected range remains locked after worksheet protection in Aspose.Cells
// Tags: Aspose.Cells worksheet protection C# | Aspose.Cells allow-edit range password | Aspose.Cells re‑protect worksheet .NET | Aspose.Cells verify protected range | Aspose.Cells Excel Xlsx protection

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, protects the first worksheet, unprotects it to insert an allow‑edit range with a separate password, re‑protects the sheet, and then confirms that the range and its password are retained. It also demonstrates an attempted edit without the range password, which fails, and finally saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Wrap the whole process in a try‑catch to handle unexpected errors.
        try
        {
            // Output workbook file.
            const string outputFile = "ProtectedRangeDemo.xlsx";

            // Passwords for worksheet and protected range.
            const string sheetPassword = "SheetPwd123";
            const string rangePassword = "RangePwd456";

            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data.
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(20);

            // 2. Protect the worksheet with a password (all protection types).
            sheet.Protect(ProtectionType.All, sheetPassword, null);
            Console.WriteLine("Worksheet initially protected.");

            // 3. Unprotect the worksheet so we can add a protected (allow‑edit) range.
            sheet.Unprotect(sheetPassword);
            Console.WriteLine("Worksheet unprotected for editing.");

            // 4. Add a protected (allow‑edit) range.
            //    The range covers cells A2:B3 (rows 1‑2, columns 0‑1 in zero‑based indexing).
            //    The Add method requires a title string followed by start row/column and size.
            int rangeIndex = sheet.AllowEditRanges.Add("MyProtectedRange", 1, 0, 2, 2);
            ProtectedRange protectedRange = sheet.AllowEditRanges[rangeIndex];
            protectedRange.Password = rangePassword;
            Console.WriteLine("Protected range added with password.");

            // 5. Re‑protect the worksheet with the original password.
            sheet.Protect(ProtectionType.All, sheetPassword, null);
            Console.WriteLine("Worksheet re‑protected.");

            // 6. Verify that the protected range still exists and retains its password.
            ProtectedRange verifyRange = sheet.AllowEditRanges[rangeIndex];
            bool rangePasswordSet = !string.IsNullOrEmpty(verifyRange?.Password);
            Console.WriteLine($"Verification: Protected range exists = {verifyRange != null}");
            Console.WriteLine($"Verification: Protected range password retained = {rangePasswordSet}");

            // Optional: attempt to edit a cell inside the protected range without providing the range password.
            // This should fail because the worksheet is protected and the range is locked.
            try
            {
                sheet.Cells["A2"].PutValue("ModifiedWithoutPassword");
                Console.WriteLine("Attempted to modify a cell inside the protected range without password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Expected failure when modifying protected cell: " + ex.Message);
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile)) ?? ".";
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook.
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
