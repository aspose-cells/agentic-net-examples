// Title: Recalculating workbook formulas after applying above‑average conditional formatting with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# recalculate workbook formulas after adding conditional formatting | C# use Workbook.CalculateFormula to update formulas dependent on conditional formatting | Apply above average conditional format and refresh formulas with Aspose.Cells .NET | How to force formula recalculation after conditional formatting in Aspose.Cells | Aspose.Cells example: conditional formatting then calculate formulas
// Tags: Workbook.CalculateFormula usage | above average conditional format Aspose.Cells | refresh formulas after conditional formatting C# | save workbook with conditional formatting Aspose.Cells | Excel conditional formatting example C#

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, fills A1:A10 with numbers, adds an above‑average conditional formatting rule to that range, calls Workbook.CalculateFormula, inserts a SUM formula in B1, recalculates again, outputs the result, and saves the file as ConditionalFormattingDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate column A with sample numeric data (A1:A10).
        for (int row = 0; row < 10; row++)
        {
            cells[row, 0].PutValue(row + 1); // Values 1 through 10.
        }

        // ------------------------------------------------------------
        // Apply conditional formatting: highlight cells that are above average.
        // ------------------------------------------------------------
        // 1. Add a new ConditionalFormattings collection entry.
        int cfIndex = worksheet.ConditionalFormattings.Add();

        // 2. Get the collection for that entry.
        FormatConditionCollection formatConditions = worksheet.ConditionalFormattings[cfIndex];

        // 3. Define the range to which the formatting applies (A1:A10).
        CellArea range = new CellArea
        {
            StartRow = 0,
            EndRow = 9,
            StartColumn = 0,
            EndColumn = 0
        };
        formatConditions.AddArea(range);

        // 4. Add an "Above Average" condition.
        int conditionIndex = formatConditions.AddCondition(FormatConditionType.AboveAverage);
        FormatCondition condition = formatConditions[conditionIndex];

        // 5. Set the style for the condition (yellow background).
        condition.Style.BackgroundColor = Color.Yellow;

        // ------------------------------------------------------------
        // Recalculate all formulas in the workbook.
        // This ensures any formulas that depend on the data affected by
        // the conditional formatting are up‑to‑date.
        // ------------------------------------------------------------
        workbook.CalculateFormula();

        // Add a formula cell to demonstrate that calculation works.
        // B1 will contain the sum of the values in A1:A10.
        cells["B1"].Formula = "=SUM(A1:A10)";

        // Recalculate again after inserting the new formula.
        workbook.CalculateFormula();

        // Output the result of the formula to the console.
        Console.WriteLine("Sum of A1:A10 = " + cells["B1"].StringValue);

        // Save the workbook to a file so you can inspect the conditional formatting.
        string outputPath = "ConditionalFormattingDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine("Workbook saved to: " + outputPath);
    }
}
