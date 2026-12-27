using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate some sample data
        cells["A1"].PutValue("Status");
        cells["A2"].PutValue("Error");
        cells["A3"].PutValue("Warning");
        cells["A4"].PutValue("Error in module");
        cells["A5"].PutValue("OK");
        cells["B2"].PutValue("All good");
        cells["B3"].PutValue("Error detected");
        cells["B4"].PutValue("Minor error");
        cells["B5"].PutValue("Complete");

        // Add a conditional formatting collection to the worksheet
        int cfIndex = worksheet.ConditionalFormattings.Add();
        FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

        // Define the range to which the conditional formatting will apply (A2:B5)
        CellArea area = new CellArea
        {
            StartRow = 1,   // Row 2 (zero‑based)
            EndRow = 4,     // Row 5
            StartColumn = 0, // Column A
            EndColumn = 1   // Column B
        };
        cfCollection.AddArea(area);

        // Add a condition that checks if the cell text contains the word "Error"
        int conditionIndex = cfCollection.AddCondition(FormatConditionType.ContainsText);
        FormatCondition condition = cfCollection[conditionIndex];
        condition.Text = "Error";

        // Create a style with red font color
        Style redFontStyle = workbook.CreateStyle();
        redFontStyle.Font.Color = Color.Red;

        // Apply the style to the condition
        condition.Style = redFontStyle;

        // Save the workbook
        string outputPath = "ConditionalFormattingError.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}