// Title: Copy a worksheet by numeric index and verify its content using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy worksheet using index and check if data matches | how to duplicate a worksheet by its position in a workbook with Aspose.Cells | validate that AddCopy(0) creates an identical sheet in Aspose.Cells .NET | compare original and copied worksheet cells after using AddCopy in C# | verify formulas and values after copying a worksheet with Aspose.Cells
// Tags: addcopy worksheet by index Aspose.Cells | worksheet duplication verification .NET | compare worksheet cells Aspose.Cells | copy worksheet with formula preservation C# | validate copied worksheet content Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, populates the first worksheet with data and a SUM formula, copies the sheet using AddCopy(0), renames the copy, and then iterates through all used cells to compare formulas and string values between the original and the copied worksheet, reporting the verification result before saving the file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet (index 0)
            Workbook workbook = new Workbook();
            Worksheet originalSheet = workbook.Worksheets[0];
            originalSheet.Name = "Original";

            // Populate some sample data in the original worksheet
            Cells cells = originalSheet.Cells;
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(2.5);
            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(1.8);
            cells["A4"].PutValue("Total:");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that B4 has a value
            workbook.CalculateFormula();

            // Copy the worksheet using its numeric index (0)
            int copiedIndex = workbook.Worksheets.AddCopy(0);
            Worksheet copiedSheet = workbook.Worksheets[copiedIndex];
            copiedSheet.Name = "CopyOfOriginal";

            // Verify duplication by comparing cell values
            bool isIdentical = CompareWorksheets(originalSheet, copiedSheet);
            Console.WriteLine(isIdentical
                ? "Verification succeeded: the copied worksheet matches the original."
                : "Verification failed: the copied worksheet does not match the original.");

            // Save the workbook to a file for visual inspection
            string outputPath = "WorksheetCopyDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    static bool CompareWorksheets(Worksheet ws1, Worksheet ws2)
    {
        Cells c1 = ws1.Cells;
        Cells c2 = ws2.Cells;

        int maxRow = Math.Max(c1.MaxDataRow, c2.MaxDataRow);
        int maxCol = Math.Max(c1.MaxDataColumn, c2.MaxDataColumn);

        for (int row = 0; row <= maxRow; row++)
        {
            for (int col = 0; col <= maxCol; col++)
            {
                Cell cell1 = c1[row, col];
                Cell cell2 = c2[row, col];

                // Compare formulas first (if any)
                string formula1 = cell1.Formula;
                string formula2 = cell2.Formula;
                if (!string.Equals(formula1, formula2, StringComparison.Ordinal))
                {
                    Console.WriteLine($"Formula mismatch at {CellIndexToName(row, col)}: \"{formula1}\" vs \"{formula2}\"");
                    return false;
                }

                // Compare values (as strings to handle different data types)
                string val1 = cell1.StringValue;
                string val2 = cell2.StringValue;
                if (!string.Equals(val1, val2, StringComparison.Ordinal))
                {
                    Console.WriteLine($"Value mismatch at {CellIndexToName(row, col)}: \"{val1}\" vs \"{val2}\"");
                    return false;
                }
            }
        }
        return true;
    }

    /// <summary>
    /// Converts zero‑based row and column indices to an Excel‑style address (e.g., A1).
    /// </summary>
    static string CellIndexToName(int row, int column)
    {
        // Convert column number to letters
        string colName = "";
        int dividend = column + 1;
        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            colName = Convert.ToChar('A' + modulo) + colName;
            dividend = (dividend - modulo) / 26;
        }
        // Row is 1‑based in Excel
        return $"{colName}{row + 1}";
    }
}
