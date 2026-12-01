// Title: Copy a range of formulas to another location with absolute references using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells copy formulas to a new range and convert them to absolute references in C# | C# Aspose.Cells how to lock cell references when copying formulas | convert relative references to absolute while copying a range with Aspose.Cells .NET | copy a row of formulas and make them absolute using Aspose.Cells API
// Tags: copy range formulas with absolute references Aspose.Cells | convert relative cell references to absolute Aspose.Cells | Aspose.Cells copy formulas between ranges C# | Excel formula absolute reference conversion Aspose.Cells | Aspose.Cells set formula programmatically C#

using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads or creates an Excel workbook, defines a source range containing formulas, and specifies a destination start cell. It iterates through each cell, converts any relative references in the formula to absolute ones using a regex helper, writes the transformed formula (or value) to the target range, and saves the workbook as output.xlsx.
class Program
{
    /// <param name="formula">The original formula string (must start with '=')</param>
    /// <returns>The formula with absolute references.</returns>
    private static string ConvertFormulaToAbsolute(string formula)
    {
        if (string.IsNullOrEmpty(formula) || !formula.StartsWith("="))
            return formula;

        // Regex to match column letters followed by row numbers (e.g., A1, BC23)
        // It ignores any $ characters that may already be present.
        string pattern = @"(?<!\$)([A-Z]+)(?<!\$)(\d+)";
        return Regex.Replace(formula, pattern, m => $"${m.Groups[1].Value}${m.Groups[2].Value}");
    }

    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. Load or create a workbook with sample data and formulas.
        // -----------------------------------------------------------------
        string inputPath = "input.xlsx";
        Workbook workbook;

        if (System.IO.File.Exists(inputPath))
        {
            workbook = new Workbook(inputPath);
        }
        else
        {
            // Create a simple workbook with formulas for the demo.
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill some numbers.
            cells["A1"].PutValue(10);
            cells["B1"].PutValue(20);
            cells["C1"].PutValue(30);

            // Add formulas that use relative references.
            cells["A2"].Formula = "=A1*2";
            cells["B2"].Formula = "=B1+A2";
            cells["C2"].Formula = "=SUM(A1:C1)";

            // Save the source workbook so you can inspect it later.
            workbook.Save(inputPath);
        }

        // -----------------------------------------------------------------
        // 2. Define source and destination ranges.
        // -----------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];
        Cells srcCells = sheet.Cells;

        // Source range: A2:C2 (the row with formulas)
        int srcFirstRow = 1;   // zero‑based index (row 2 in Excel)
        int srcFirstCol = 0;   // column A
        int srcRowCount = 1;
        int srcColCount = 3;

        // Destination start cell (top‑left corner of the target range)
        int destFirstRow = 4;  // row 5 in Excel (E5 will be the first cell)
        int destFirstCol = 4;  // column E

        // -----------------------------------------------------------------
        // 3. Copy each formula, converting relative references to absolute.
        // -----------------------------------------------------------------
        for (int r = 0; r < srcRowCount; r++)
        {
            for (int c = 0; c < srcColCount; c++)
            {
                Cell srcCell = srcCells[srcFirstRow + r, srcFirstCol + c];
                string srcFormula = srcCell.Formula;

                if (!string.IsNullOrEmpty(srcFormula))
                {
                    // Convert to absolute references.
                    string absFormula = ConvertFormulaToAbsolute(srcFormula);

                    // Place the converted formula into the destination cell.
                    Cell destCell = srcCells[destFirstRow + r, destFirstCol + c];
                    destCell.Formula = absFormula;
                }
                else
                {
                    // If there is no formula, just copy the value.
                    Cell destCell = srcCells[destFirstRow + r, destFirstCol + c];
                    destCell.PutValue(srcCell.Value);
                }
            }
        }

        // -----------------------------------------------------------------
        // 4. Save the result.
        // -----------------------------------------------------------------
        string outputPath = "output.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Formulas copied with absolute references and saved to '{outputPath}'.");
    }
}
