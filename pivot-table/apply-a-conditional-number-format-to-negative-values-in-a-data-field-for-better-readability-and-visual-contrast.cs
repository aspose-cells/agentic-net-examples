// Title: Apply a conditional number format that highlights negative values in red within an Excel column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# conditional formatting to show negative numbers in red | how to set custom number format for negative values in Excel with Aspose.Cells .NET | C# code example for applying red color to negative cells using Aspose.Cells | conditional number format for negative amounts in a worksheet using Aspose.Cells | apply less‑than‑zero conditional style to a column with Aspose.Cells for .NET
// Tags: conditional formatting negative numbers Aspose.Cells | custom number format red negative Aspose.Cells C# | apply style to cell range Aspose.Cells | less than zero format condition Aspose.Cells | Excel column conditional number format Aspose.Cells

using System;
using Aspose.Cells;
using System.Drawing;

// The sample creates a new workbook, fills column B with positive, negative, and zero amounts, defines the range B2:B6, adds a conditional formatting rule that triggers on values less than zero, and applies a custom number format "#,##0;[Red]-#,##0;0" so negative numbers appear in red with a minus sign, then saves the file as ConditionalNumberFormat.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data including positive and negative numbers
            // Header
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Amount");

            // Data rows
            string[] items = { "Revenue", "Cost", "Profit", "Loss", "Adjustment" };
            double[] amounts = { 15000, -5000, 10000, -2000, 0 };

            for (int i = 0; i < items.Length; i++)
            {
                cells[i + 2, 0].PutValue(items[i]);          // Column A
                cells[i + 2, 1].PutValue(amounts[i]);       // Column B
            }

            // Define the range that contains the numeric values (B2:B6)
            int firstRow = 1;   // zero‑based index (row 2 in Excel)
            int firstCol = 1;   // column B
            int totalRows = items.Length;
            int totalCols = 1;

            // Add a conditional formatting rule to the range
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection fcs = sheet.ConditionalFormattings[cfIndex];

            // Apply the rule to the desired area
            CellArea area = new CellArea
            {
                StartRow = firstRow,
                EndRow = firstRow + totalRows - 1,
                StartColumn = firstCol,
                EndColumn = firstCol + totalCols - 1
            };
            fcs.AddArea(area);

            // Condition: cell value less than 0 (negative numbers)
            int conditionIndex = fcs.AddCondition(FormatConditionType.CellValue, OperatorType.LessThan, "0", null);
            FormatCondition condition = fcs[conditionIndex];

            // Create a style with a custom number format that shows negatives in red with a minus sign
            Style negativeStyle = workbook.CreateStyle();
            // Custom format: positive;negative;zero
            negativeStyle.Custom = "#,##0;[Red]-#,##0;0";

            // Assign the style to the condition
            condition.Style = negativeStyle;

            // Save the workbook
            string outputPath = "ConditionalNumberFormat.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while applying conditional number format:");
            Console.WriteLine(ex.Message);
        }
    }
}
