// Title: How to use Aspose.Cells for .NET to protect a worksheet, allow formatting, and block row insertion with a password
// Common Searches: Aspose.Cells C# protect worksheet allow cell formatting but prevent inserting rows | set worksheet protection options in Aspose.Cells .NET to enable formatting and disable row insertion | C# Aspose.Cells protect sheet with password while allowing row and column formatting | configure advanced protection in Aspose.Cells to unlock cells for formatting and block row insertion | Aspose.Cells protect existing workbook and customize allowed actions like formatting and row deletion
// Tags: worksheet protection allow formatting Aspose.Cells | disable row insertion Aspose.Cells protection | unlock cells for protected sheet Aspose.Cells | password protected worksheet Aspose.Cells .NET | custom protection options Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, unlocks all cells so they can be formatted after protection, configures the worksheet's Protection object to allow cell, row, and column formatting while disallowing row insertion, applies additional permissions, protects the sheet with a password using ProtectionType.All, and saves the file as an Xlsx document.
class Program
{
    static void Main()
    {
        // Paths for the source and the resulting workbook
        string inputPath = "input.xlsx";
        string outputPath = "protected.xlsx";

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a new one
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Worksheet wsNew = workbook.Worksheets[0];
            wsNew.Name = "Sheet1";

            // Populate a few cells so the file is not empty
            wsNew.Cells["A1"].PutValue("Item");
            wsNew.Cells["B1"].PutValue("Quantity");
            wsNew.Cells["A2"].PutValue("Apple");
            wsNew.Cells["B2"].PutValue(10);
            wsNew.Cells["A3"].PutValue("Banana");
            wsNew.Cells["B3"].PutValue(20);

            Console.WriteLine("Created a new workbook because the input file was not found.");
        }

        // Work with the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // --------------------------------------------------------------------
        // Step 1: Unlock all cells so that formatting can be changed while the
        //         sheet is protected. By default cells are locked.
        // --------------------------------------------------------------------
        Style unlockedStyle = workbook.CreateStyle();
        unlockedStyle.IsLocked = false; // make cells editable when protected

        StyleFlag styleFlag = new StyleFlag();
        styleFlag.Locked = true; // apply the Locked attribute

        // Apply the unlocked style to the whole sheet
        worksheet.Cells.ApplyStyle(unlockedStyle, styleFlag);

        // --------------------------------------------------------------------
        // Step 2: Configure advanced protection options
        // --------------------------------------------------------------------
        Protection protection = worksheet.Protection;

        // Allow formatting (cells, rows, columns) while still protecting other actions
        protection.AllowFormattingCell = true;
        protection.AllowFormattingRow = true;
        protection.AllowFormattingColumn = true;

        // Disallow row insertion
        protection.AllowInsertingRow = false;

        // Optional: keep other operations allowed or disallowed as needed
        protection.AllowDeletingRow = true;
        protection.AllowDeletingColumn = true;
        protection.AllowSorting = true;
        protection.AllowFiltering = true;

        // --------------------------------------------------------------------
        // Step 3: Protect the worksheet with a password
        // --------------------------------------------------------------------
        string password = "Secret123";
        worksheet.Protect(ProtectionType.All, password, null);

        // --------------------------------------------------------------------
        // Step 4: Save the protected workbook
        // --------------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with protection to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
