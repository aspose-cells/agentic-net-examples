// Title: How to unprotect an Excel worksheet, edit a named range, and re‑protect it with a new password using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unprotect worksheet, modify named range, then protect with new password | Update cells in a named range after removing sheet protection with Aspose.Cells | Aspose.Cells example for changing worksheet protection password after editing a named range | Load protected XLSX, unprotect sheet, edit range, and re‑apply protection in C# | Retrieve and edit a named range in a protected workbook using Aspose.Cells
// Tags: unprotect worksheet Aspose.Cells C# | named range editing Aspose.Cells | protect worksheet with password Aspose.Cells | load protected XLSX Aspose.Cells | change worksheet protection password Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads a password‑protected Excel workbook, unprotects the first worksheet using the current password, retrieves a specified named range, updates every cell in that range, then re‑protects the worksheet with a new password and saves the result to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        const string inputPath = "ProtectedWorkbook.xlsx";
        const string outputPath = "ModifiedWorkbook.xlsx";

        // Passwords
        const string currentSheetPassword = "sheetPwd";
        const string newSheetPassword = "newPwd";

        // Name of the range to modify
        const string namedRangeName = "MyRange";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file '{inputPath}' not found.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook '{inputPath}': {ex.Message}");
            return;
        }

        // Assume the first worksheet is the target
        Worksheet sheet = workbook.Worksheets[0];
        Console.WriteLine($"Worksheet '{sheet.Name}' loaded. Protected: {sheet.IsProtected}");

        // Unprotect the worksheet using the current password
        try
        {
            sheet.Unprotect(currentSheetPassword);
            Console.WriteLine("Worksheet successfully unprotected.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to unprotect worksheet: {ex.Message}");
            return;
        }

        // Retrieve the named range (fully qualify to avoid ambiguity with System.Range)
        Aspose.Cells.Range range = null;
        try
        {
            range = workbook.Worksheets.GetRangeByName(namedRangeName);
            if (range == null)
            {
                Console.WriteLine($"Named range '{namedRangeName}' not found.");
                return;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving named range '{namedRangeName}': {ex.Message}");
            return;
        }

        // Modify the cells inside the named range (example: set each cell to "Updated")
        try
        {
            int startRow = range.FirstRow;
            int startCol = range.FirstColumn;
            int rowCount = range.RowCount;
            int colCount = range.ColumnCount;

            for (int r = 0; r < rowCount; r++)
            {
                for (int c = 0; c < colCount; c++)
                {
                    sheet.Cells[startRow + r, startCol + c].PutValue("Updated");
                }
            }

            Console.WriteLine($"Named range '{namedRangeName}' modified successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error modifying named range: {ex.Message}");
            return;
        }

        // Re‑apply protection with a new password
        try
        {
            sheet.Protect(ProtectionType.All, newSheetPassword, null);
            Console.WriteLine("Worksheet re‑protected with new password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to protect worksheet: {ex.Message}");
            return;
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
