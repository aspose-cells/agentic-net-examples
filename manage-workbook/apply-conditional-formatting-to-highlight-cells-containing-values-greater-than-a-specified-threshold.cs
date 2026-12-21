// Title: C# example: Apply Aspose.Cells conditional formatting to highlight cells greater than a specified threshold in an XLSX worksheet
// Common Searches: c# aspose.cells add conditional formatting for values greater than a threshold | how to highlight Excel cells above a numeric limit using Aspose.Cells .NET | aspose.cells formatcondition greaterthan operator example in C# | apply background color to cells that exceed a value in an XLSX file with Aspose.Cells | create conditional formatting rule for a column range in Aspose.Cells C#
// Tags: aspose.cells conditional formatting greaterthan example | c# apply conditional formatting to excel range with aspose.cells | highlight cells above threshold in xlsx using aspose.cells | set cell style based on numeric condition aspose.cells .net | formatconditiontype cellvalue rule with background fill aspose.cells

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a new workbook, populates cells A1:A10 with numeric data, defines a conditional formatting rule on that range using the GreaterThan operator and a configurable threshold, applies a light coral solid fill style to cells meeting the condition, and saves the result as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Define the threshold value (could also be read from args or user input)
        double threshold = 75.0;

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data in column A (A1:A10)
        for (int i = 0; i < 10; i++)
        {
            // Example values ranging from 60 to 90
            double value = 60 + i * 3;
            cells[i, 0].PutValue(value);
        }

        // Add a conditional formatting collection to the worksheet
        int cfIndex = sheet.ConditionalFormattings.Add();
        FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

        // Define the range to which the conditional formatting will be applied (A1:A10)
        CellArea area = new CellArea
        {
            StartRow = 0,
            EndRow = 9,
            StartColumn = 0,
            EndColumn = 0
        };
        cfCollection.AddArea(area);

        // Add a condition of type CellValue (greater than the threshold)
        int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
        FormatCondition condition = cfCollection[conditionIndex];

        // Set the operator and the threshold formula
        condition.Operator = OperatorType.GreaterThan;
        condition.Formula1 = threshold.ToString(System.Globalization.CultureInfo.InvariantCulture);

        // Define the style to apply when the condition is met (e.g., light red fill)
        Style style = workbook.CreateStyle();
        style.ForegroundColor = Color.LightCoral;
        style.Pattern = BackgroundType.Solid;
        condition.Style = style;

        // Save the workbook to a file
        string outputPath = "ConditionalFormattingDemo.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
