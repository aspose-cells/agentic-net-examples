// Title: Merge cells B1:B3, lock the merged range with a password, and save as XLS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge cells B1:B3 and set password protection | how to lock only a merged range while keeping other cells editable in Aspose.Cells | save a workbook with a protected merged area as an XLS file using Aspose.Cells | C# worksheet protection with password after merging cells in Aspose.Cells | apply locked style to merged cells and export to XLS with Aspose.Cells
// Tags: merge cell range Aspose.Cells | apply locked style to merged range Aspose.Cells | worksheet protect method Aspose.Cells | unlock all other cells Aspose.Cells | XLS save options Aspose.Cells

using System;
using Aspose.Cells;

// Creates a new workbook, merges cells B1:B3, applies a locked style to the merged area while unlocking the rest of the sheet, protects the worksheet with a password, and saves the file as an XLS workbook using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Merge cells B1:B3 (zero‑based indices: row 0, column 1)
        // Merge 3 rows and 1 column starting at B1
        cells.Merge(0, 1, 3, 1);

        // Optional: put some text into the merged area
        cells["B1"].PutValue("Protected Merged Area");

        // Create a style that locks cells (default is locked, but we set it explicitly)
        Style lockedStyle = workbook.CreateStyle();
        lockedStyle.IsLocked = true;

        // Apply the locked style to the merged range
        // The merged range occupies B1:B3, so apply to the top‑left cell (the style propagates)
        cells["B1"].SetStyle(lockedStyle);

        // Unlock all other cells in the worksheet so they remain editable after protection
        Style unlockedStyle = workbook.CreateStyle();
        unlockedStyle.IsLocked = false;
        // Example: unlock the whole sheet first
        cells.ApplyStyle(unlockedStyle, new StyleFlag { All = true });

        // Re‑apply the locked style to the merged region (overwrites the unlock)
        cells["B1"].SetStyle(lockedStyle);

        // Protect the worksheet with a password.
        // ProtectionType.All protects everything (including locked cells) while allowing unlocked cells to be edited.
        string password = "MySecretPwd";
        sheet.Protect(ProtectionType.All, password, null);

        // Save the workbook as an XLS file using XlsSaveOptions
        XlsSaveOptions saveOptions = new XlsSaveOptions();
        workbook.Save("MergedProtected.xls", saveOptions);

        Console.WriteLine("Workbook created, cells merged, region protected, and saved as 'MergedProtected.xls'.");
    }
}
