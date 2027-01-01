// Title: How to use Aspose.Cells for .NET to apply expression‑based conditional formatting that highlights sales figures exceeding a threshold
// Common Searches: Aspose.Cells C# add conditional formatting with expression to highlight values above 100 | C# conditional formatting formula for numeric column using Aspose.Cells | Apply red background to cells greater than a threshold in Aspose.Cells workbook | Set up expression‑based conditional formatting range B2:B6 in Aspose.Cells .NET | Highlight sales column when value exceeds limit using Aspose.Cells API | Create conditional formatting rule with Formula1 in Aspose.Cells C#
// Tags: expression based conditional formatting Aspose.Cells .NET | conditional formatting numeric column threshold | red background style Aspose.Cells | formula1 condition for sales values | conditional formatting range B2:B6 Aspose.Cells | cell style for high sales values Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, fills column A with item names and column B with sales figures, defines a threshold of 100, and adds an expression‑based conditional formatting rule to the B2:B6 range. Cells meeting or exceeding the threshold are styled with a solid red background, white bold font, and the workbook is saved as an XLSX file.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data (e.g., sales figures)
        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Sales");
        string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
        double[] sales = { 85, 120, 95, 150, 70 };

        for (int i = 0; i < items.Length; i++)
        {
            cells[i + 1, 0].PutValue(items[i]);   // Column A
            cells[i + 1, 1].PutValue(sales[i]);   // Column B
        }

        // Define a threshold value
        double threshold = 100;

        // Add conditional formatting to highlight sales > threshold
        // 1. Create a new conditional formatting collection
        int cfIndex = sheet.ConditionalFormattings.Add();
        FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

        // 2. Define the range to which the formatting will be applied (B2:B6)
        CellArea area = new CellArea
        {
            StartRow = 1,   // B2 (zero‑based index)
            EndRow = items.Length,
            StartColumn = 1,
            EndColumn = 1
        };
        cfCollection.AddArea(area);

        // 3. Add an expression‑based condition
        //    The formula must return TRUE for cells that meet the condition.
        //    Use an absolute column reference so the formula works for each row.
        int conditionIndex = cfCollection.AddCondition(FormatConditionType.Expression);
        FormatCondition condition = cfCollection[conditionIndex];
        condition.Formula1 = $"=$B{area.StartRow + 1}>={threshold}";

        // 4. Define the style to apply when the condition is true
        Style style = condition.Style;
        style.ForegroundColor = Color.Red;
        style.Pattern = BackgroundType.Solid;
        style.Font.Color = Color.White;
        style.Font.IsBold = true;

        // Optional: Re‑calculate formulas (not needed here because we used a static formula)
        // workbook.CalculateFormula();

        // Save the workbook
        string outputPath = "ConditionalFormatting_Threshold.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to '{outputPath}'. Conditional formatting applied.");
    }
}
