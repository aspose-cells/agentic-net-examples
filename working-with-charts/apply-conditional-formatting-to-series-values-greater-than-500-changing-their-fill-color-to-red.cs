// Title: How to apply red fill conditional formatting for cells with values over 500 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# conditional formatting cells greater than 500 red background | C# code to highlight Excel cells above 500 with red fill using Aspose.Cells | Apply cell value condition >500 in Aspose.Cells workbook C# example | Set red solid fill for high numeric values in Aspose.Cells .NET | Create conditional formatting rule for values over 500 in Aspose.Cells C#
// Tags: conditional formatting red fill Aspose.Cells | cell value greater than 500 condition Aspose.Cells | apply conditional formatting to range Aspose.Cells C# | format condition collection example Aspose.Cells | highlight high numeric values Excel Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, fills column A with numbers, defines the range A1:A5, adds a conditional formatting rule that triggers when a cell value exceeds 500, applies a red solid fill style to that rule, and saves the file as ConditionalFormattingDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data in column A
            Cells cells = worksheet.Cells;
            cells["A1"].PutValue(120);
            cells["A2"].PutValue(750);
            cells["A3"].PutValue(430);
            cells["A4"].PutValue(980);
            cells["A5"].PutValue(250);

            // Define the range to which the conditional formatting will be applied
            string rangeAddress = "A1:A5";

            // Add a new conditional formatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Add the target area
            CellArea area = new CellArea();
            area.StartRow = 0;      // Row 1 (zero‑based)
            area.EndRow = 4;        // Row 5
            area.StartColumn = 0;   // Column A
            area.EndColumn = 0;     // Column A
            cfCollection.AddArea(area);

            // Add a condition: cell value greater than 500
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan;
            condition.Formula1 = "500";

            // Create a style with red fill
            Style redStyle = workbook.CreateStyle();
            redStyle.ForegroundColor = Color.Red;
            redStyle.Pattern = BackgroundType.Solid;

            // Apply the style to the condition
            condition.Style = redStyle;

            // Save the workbook
            string outputPath = "ConditionalFormattingDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine($"Conditional formatting applied to range {rangeAddress} for values > 500 (red fill).");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
