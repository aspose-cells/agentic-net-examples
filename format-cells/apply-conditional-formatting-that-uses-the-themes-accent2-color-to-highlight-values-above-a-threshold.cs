// Title: Apply conditional formatting using the workbook’s Accent2 theme color to highlight values above a threshold with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to highlight cells greater than a value using the workbook theme Accent2 color | Aspose.Cells conditional formatting with theme colors in .NET | Apply solid background style from workbook theme to cells exceeding a threshold using Aspose.Cells | Retrieve Accent2 color from workbook theme and use it in conditional formatting Aspose.Cells C# | Create conditional formatting rule for cell values greater than 60 in Aspose.Cells
// Tags: conditional formatting with theme accent2 color | apply solid background style Aspose.Cells | cell value greater than threshold condition | retrieve workbook theme color Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, fills cells A1:A10 with random numbers, defines a threshold of 60, adds a conditional formatting rule that highlights cells with values above the threshold, retrieves the workbook's Accent2 theme color, applies it as a solid background style to the rule, and saves the workbook as an XLSX file.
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

            // Populate sample data in column A (rows 1-10)
            const int startRow = 0; // zero‑based index
            const int endRow = 9;
            Random rnd = new Random();
            for (int i = startRow; i <= endRow; i++)
            {
                // Random values between 10 and 100
                double value = rnd.Next(10, 101);
                cells[i, 0].PutValue(value);
            }

            // Define the threshold
            double threshold = 60.0;

            // Add a conditional formatting collection to the worksheet
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

            // Define the cell area to which the rule applies (A1:A10)
            CellArea area = new CellArea
            {
                StartRow = startRow,
                EndRow = endRow,
                StartColumn = 0,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add a condition of type CellValue (greater than threshold)
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan; // corrected operator
            condition.Formula1 = threshold.ToString(System.Globalization.CultureInfo.InvariantCulture);

            // Retrieve the workbook's theme Accent2 color
            Color accent2 = workbook.GetThemeColor(ThemeColorType.Accent2);

            // Create a style that uses the Accent2 background color
            Style style = workbook.CreateStyle();
            style.BackgroundColor = accent2;
            style.Pattern = BackgroundType.Solid; // Ensure solid fill

            // Apply the style to the condition
            condition.Style = style;

            // Save the workbook
            string outputPath = "ConditionalFormattingAccent2.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
