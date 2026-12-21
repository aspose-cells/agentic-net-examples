// Title: Verify that a conditional formatting rule retains its Accent2 theme color index after changing the workbook theme using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# check conditional formatting theme color after SetThemeColor | how to keep conditional formatting theme index unchanged when modifying workbook theme in Aspose.Cells | validate conditional formatting reference to Accent2 theme color after changing workbook theme in .xlsx with Aspose.Cells | C# Aspose.Cells verify conditional formatting still uses original theme color index after workbook theme change | test conditional formatting theme color consistency after workbook.SetThemeColor call
// Tags: conditional formatting theme color index validation | Aspose.Cells SetThemeColor impact on conditional formatting | C# verify workbook theme color reference | Excel theme color consistency with Aspose.Cells | foreground theme color usage in conditional formatting

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, populates cells A1:A5, adds a conditional formatting rule that highlights values greater than 3 using the Accent2 theme color, captures the theme color reference, changes the workbook's Accent2 color to blue via SetThemeColor, captures the reference again, compares the color type and tint to ensure the rule still points to the same theme color index, outputs the verification result, and saves the file as ConditionalFormattingThemeValidation.xlsx.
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

            // Populate sample numeric data in column A (A1:A5)
            for (int i = 0; i < 5; i++)
            {
                cells[i, 0].PutValue(i + 1); // Values 1,2,3,4,5
            }

            // ------------------------------------------------------------
            // Add a conditional formatting rule that highlights values > 3
            // using a theme color (Accent2). This will let us verify that
            // the rule continues to reference the same theme color after the
            // workbook theme is changed.
            // ------------------------------------------------------------
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Define the cell area the rule applies to (A1:A5)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 4,
                StartColumn = 0,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add a "Cell Value > 3" condition
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan;
            condition.Formula1 = "3";

            // Create a style that uses a theme color (Accent2) for the foreground
            Style themeStyle = workbook.CreateStyle();
            themeStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0); // No tint
            themeStyle.Pattern = BackgroundType.Solid;
            condition.Style = themeStyle;

            // Capture the theme color reference before changing the workbook theme
            ThemeColor beforeTheme = condition.Style.ForegroundThemeColor;
            Console.WriteLine($"Before theme change: Type = {beforeTheme.ColorType}, Tint = {beforeTheme.Tint}");

            // ------------------------------------------------------------
            // Change the workbook theme by modifying a theme color.
            // This keeps the same theme color indices while altering the actual color.
            // ------------------------------------------------------------
            try
            {
                // Change Accent2 to a different color (e.g., Blue)
                workbook.SetThemeColor(ThemeColorType.Accent2, Color.Blue);
                Console.WriteLine("Workbook theme color Accent2 changed to Blue.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to change theme color: {ex.Message}");
            }

            // Capture the theme color reference after the theme change
            ThemeColor afterTheme = condition.Style.ForegroundThemeColor;
            Console.WriteLine($"After theme change: Type = {afterTheme.ColorType}, Tint = {afterTheme.Tint}");

            // Validate that the conditional formatting still points to the same theme color
            bool isReferenceUnchanged = beforeTheme.ColorType == afterTheme.ColorType &&
                                        Math.Abs(beforeTheme.Tint - afterTheme.Tint) < 1e-9;

            Console.WriteLine($"Conditional formatting theme reference unchanged: {isReferenceUnchanged}");

            // Save the workbook for manual inspection if needed
            string outputPath = "ConditionalFormattingThemeValidation.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
