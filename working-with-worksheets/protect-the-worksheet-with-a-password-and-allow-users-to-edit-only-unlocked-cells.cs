using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "ProtectedSheet";

            // -----------------------------------------------------------------
            // 2. Populate some sample data.
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Quantity");
            worksheet.Cells["A2"].PutValue("Apples");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("Oranges");
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["A4"].PutValue("Total");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // -----------------------------------------------------------------
            // 3. Unlock the cells that users are allowed to edit (B2:B3).
            //    By default all cells are locked, so we create a style with
            //    IsLocked = false and apply it to the desired range.
            // -----------------------------------------------------------------
            Style unlockedStyle = workbook.CreateStyle();
            unlockedStyle.IsLocked = false; // make cells editable

            StyleFlag styleFlag = new StyleFlag();
            styleFlag.Locked = true; // apply the Locked attribute from the style

            // Fully qualify Aspose.Cells.Range to avoid ambiguity with System.Range
            Aspose.Cells.Range editableRange = worksheet.Cells.CreateRange("B2:B3");
            editableRange.ApplyStyle(unlockedStyle, styleFlag);

            // -----------------------------------------------------------------
            // 4. Protect the worksheet with a password.
            //    Use ProtectionType.All to protect everything, then configure
            //    the Protection object to allow selecting unlocked cells.
            // -----------------------------------------------------------------
            string password = "MySecretPwd";
            worksheet.Protect(ProtectionType.All, password, null);

            // Allow users to select unlocked cells but not locked ones.
            worksheet.Protection.AllowSelectingLockedCell = false;
            worksheet.Protection.AllowSelectingUnlockedCell = true;

            // -----------------------------------------------------------------
            // 5. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "ProtectedWorksheet.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            Console.WriteLine("The worksheet is protected with a password.");
            Console.WriteLine("Only cells B2 and B3 are editable (unlocked).");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}