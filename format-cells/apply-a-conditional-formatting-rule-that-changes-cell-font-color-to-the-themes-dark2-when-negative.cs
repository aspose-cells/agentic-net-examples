// Title: Apply conditional formatting to change font color to the Dark2 theme accent for negative values with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# conditional formatting font color Dark2 for values less than zero | set theme accent color for negative numbers using Aspose.Cells conditional format | C# example of applying a less‑than‑zero conditional format with theme color in Aspose.Cells | how to use GetThemeColor to style negative cells in an Aspose.Cells workbook | apply conditional formatting to column A based on negative values in Aspose.Cells .NET
// Tags: conditional formatting less than zero Aspose.Cells | theme accent Dark2 font color Aspose.Cells | apply style to conditional format C# | negative value conditional format .NET | Aspose.Cells GetThemeColor usage

using System;
using Aspose.Cells;

// The sample creates a workbook, fills column A with alternating positive and negative numbers, defines a conditional formatting range (A1:A10), adds a CellValue condition for values less than 0, creates a style whose font color uses the workbook's Accent2 (Dark2) theme color, assigns the style to the condition, and saves the file as ConditionalFormatting_Negative_Dark2.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (positive for even rows, negative for odd rows)
            for (int i = 0; i < 10; i++)
            {
                double value = (i % 2 == 0) ? i + 1 : -(i + 1);
                sheet.Cells[i, 0].PutValue(value); // Column A
            }

            // Define the range A1:A10 for conditional formatting
            CellArea range = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };

            // Add a new ConditionalFormatting collection
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];
            cfCollection.AddArea(range);

            // Add a condition based on cell value
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.LessThan;
            condition.Formula1 = "0";

            // Create a style and set the font color to a theme accent color (used as Dark2 equivalent)
            Style style = workbook.CreateStyle();
            style.Font.Color = workbook.GetThemeColor(ThemeColorType.Accent2); // Accent2 approximates Dark2

            // Apply the style to the condition
            condition.Style = style;

            // Save the workbook
            string outputPath = "ConditionalFormatting_Negative_Dark2.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
