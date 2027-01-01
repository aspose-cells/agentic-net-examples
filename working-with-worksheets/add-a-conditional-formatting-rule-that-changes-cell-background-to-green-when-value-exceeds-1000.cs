using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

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

            // Populate sample numeric data in column A (A1:A10)
            for (int i = 0; i < 10; i++)
            {
                // Values range from 500 to 1500
                cells[i, 0].PutValue(500 + i * 100);
            }

            // Define the range for conditional formatting (A1:A10)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };

            // Add a new conditional formatting rule to the worksheet
            int cfIndex = sheet.ConditionalFormattings.Add();

            // Retrieve the FormatConditionCollection for the new rule
            FormatConditionCollection fcc = sheet.ConditionalFormattings[cfIndex];

            // Set the target range
            fcc.AddArea(area);

            // Condition: cell value greater than 1000
            int conditionIndex = fcc.AddCondition(
                FormatConditionType.CellValue,
                OperatorType.GreaterThan,
                "1000",
                string.Empty); // use empty string instead of null

            // Get the created condition
            FormatCondition condition = fcc[conditionIndex];

            // Create a style with green background
            Style style = workbook.CreateStyle();
            style.ForegroundColor = Color.Green;
            style.Pattern = BackgroundType.Solid;

            // Apply the style to the condition
            condition.Style = style;

            // Save the workbook
            string outputPath = "ConditionalFormattingDemo.xlsx";

            // Ensure the directory exists (if a directory is specified)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Conditional formatting applied.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}