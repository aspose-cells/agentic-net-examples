// Title: C# Aspose.Cells example: Apply conditional formatting with the workbook’s Accent2 theme color to highlight values greater than a threshold
// Common Searches: C# Aspose.Cells conditional formatting using theme Accent2 color for values above 50 | How to set Excel conditional formatting to use workbook theme colors in Aspose.Cells C# | Apply a greater‑than rule with solid fill style from GetThemeColor in Aspose.Cells | Sample code for conditional formatting with Accent2 theme color in Aspose.Cells | Aspose.Cells C# highlight cells over a threshold using theme accent color
// Tags: Aspose.Cells conditional formatting with theme color | C# conditional formatting Accent2 Excel | GetThemeColor usage in Aspose.Cells | highlight cells greater than threshold Aspose.Cells | solid fill style conditional rule C#

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a new workbook, fills column A (A1:A10) with values 10‑100, defines a conditional formatting range, adds a rule that triggers when a cell value exceeds 50, builds a style that uses the workbook's Accent2 theme color with a solid fill, applies the style to the rule, and saves the file as ConditionalFormattingAccent2.xlsx.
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

            // Populate sample data (values 10 to 100)
            for (int row = 0; row < 10; row++)
            {
                cells[row, 0].PutValue((row + 1) * 10); // Column A
            }

            // Define the range to which the conditional formatting will be applied (A1:A10)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };

            // Add a new ConditionalFormatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            var cfCollection = worksheet.ConditionalFormattings[cfIndex];
            cfCollection.AddArea(area);

            // Add a condition: Cell value greater than the threshold (e.g., 50)
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            var condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan;
            condition.Formula1 = "50";

            // Create a style that uses the workbook's theme Accent2 color
            Style accentStyle = workbook.CreateStyle();
            accentStyle.ForegroundColor = workbook.GetThemeColor(ThemeColorType.Accent2);
            accentStyle.Pattern = BackgroundType.Solid; // Solid fill

            // Assign the style to the condition
            condition.Style = accentStyle;

            // Prepare output path
            string outputPath = "ConditionalFormattingAccent2.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));

            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
