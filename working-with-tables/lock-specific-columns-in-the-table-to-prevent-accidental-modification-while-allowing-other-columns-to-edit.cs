// Title: Lock specific columns in an Excel worksheet while allowing other columns to be edited with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# lock column A and C but keep other columns editable | protect Excel worksheet with column-level locking using Aspose.Cells .NET | apply locked style to selected columns in Aspose.Cells workbook | how to set IsLocked property for specific columns in Aspose.Cells C# | create range for column protection and protect sheet without password Aspose.Cells
// Tags: column-level locking Aspose.Cells | worksheet protection with column styles .NET | apply Style.IsLocked to column range | create range for column protection Aspose.Cells | unlock other columns Aspose.Cells | protect worksheet without password Aspose.Cells

using System;
using Aspose.Cells;

// Alias to avoid conflict with System.Range introduced in C# 8.0
using AsposeRange = Aspose.Cells.Range;

// The example creates a workbook, fills a 5x5 range, locks designated columns by applying a locked style, unlocks the remaining columns, protects the worksheet, and saves the file as an XLSX using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data (5 rows, 5 columns)
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Define which columns should be locked (0‑based indexes)
            // Example: lock column A (0) and column C (2)
            int[] lockedColumns = new int[] { 0, 2 };

            // Determine the used range
            int firstRow = worksheet.Cells.MinDataRow;
            int lastRow = worksheet.Cells.MaxDataRow;
            int totalRows = lastRow - firstRow + 1;

            // Create a style for locked cells
            Style lockedStyle = workbook.CreateStyle();
            lockedStyle.IsLocked = true;
            StyleFlag lockedFlag = new StyleFlag { All = true, Locked = true };

            // Apply locked style to each specified column
            foreach (int colIndex in lockedColumns)
            {
                // Create a range that covers all rows in the current column
                AsposeRange colRange = worksheet.Cells.CreateRange(firstRow, colIndex, totalRows, 1);
                colRange.ApplyStyle(lockedStyle, lockedFlag);
            }

            // Create a style for unlocked cells (explicitly set IsLocked = false)
            Style unlockedStyle = workbook.CreateStyle();
            unlockedStyle.IsLocked = false;
            StyleFlag unlockedFlag = new StyleFlag { All = true, Locked = false };

            // Apply unlocked style to all other columns
            for (int col = 0; col <= worksheet.Cells.MaxDataColumn; col++)
            {
                if (Array.IndexOf(lockedColumns, col) >= 0)
                    continue; // already locked

                AsposeRange colRange = worksheet.Cells.CreateRange(firstRow, col, totalRows, 1);
                colRange.ApplyStyle(unlockedStyle, unlockedFlag);
            }

            // Protect the worksheet so that locked cells cannot be edited
            // No password is set; you can provide one if needed
            worksheet.Protect(ProtectionType.All);

            // Save the workbook
            string outputPath = "LockedColumnsDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Columns A and C are locked; other columns are editable when the sheet is protected.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
