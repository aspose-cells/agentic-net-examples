// Title: Applying Accent4 theme color intensity with conditional formatting in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set conditional formatting fill color using Accent4 theme tint | Create conditional formatting rule for values greater than 5 with theme color in Aspose.Cells | How to apply solid fill style with Accent4 theme color intensity in Excel using Aspose.Cells .NET | Use ThemeColor and tint in Aspose.Cells conditional formatting example | Conditional formatting accent4 dark tint code sample Aspose.Cells C#
// Tags: apply accent4 theme tint in conditional formatting | Aspose.Cells style with solid fill and theme color | C# conditional formatting based on cell value threshold | Excel workbook conditional formatting using ThemeColor API | Aspose.Cells conditional formatting for numeric range

using System;
using Aspose.Cells;

// The example creates a new workbook, fills cells A1:A10 with numbers 1‑10, adds a conditional formatting rule that triggers for values greater than 5, and applies a solid‑fill style using the Accent4 theme color with a -0.5 tint (darkening) before saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data in column A (A1:A10)
            for (int row = 0; row < 10; row++)
            {
                cells[row, 0].PutValue(row + 1); // Values 1..10
            }

            // Add a conditional formatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Define the range to which the conditional formatting will be applied (A1:A10)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add a condition: format cells with value greater than 5
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan;
            condition.Formula1 = "5";

            // Create a style that uses the Accent4 theme color with a specific intensity (tint)
            // Tint value: -0.5 darkens the color by 50%, 0.5 would lighten by 50%
            Style style = workbook.CreateStyle();
            style.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent4, -0.5);
            style.Pattern = BackgroundType.Solid; // Apply the foreground color as solid fill

            // Assign the style to the conditional formatting rule
            condition.Style = style;

            // Save the workbook
            string outputPath = "ConditionalFormatting_Accent4Intensity.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
