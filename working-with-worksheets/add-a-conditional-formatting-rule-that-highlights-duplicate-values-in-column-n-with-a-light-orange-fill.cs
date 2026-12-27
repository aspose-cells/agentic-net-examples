using System;
using Aspose.Cells;
using System.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the cell area that covers column N (zero‑based index 13)
            // Here we apply the rule to rows 1 through 1000 (N1:N1000)
            CellArea columnNArea = new CellArea
            {
                StartRow = 0,      // Row 1 (zero‑based)
                EndRow = 999,      // Row 1000
                StartColumn = 13,  // Column N
                EndColumn = 13
            };

            // Add a new ConditionalFormatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Associate the defined area with this ConditionalFormatting
            cfCollection.AddArea(columnNArea);

            // Add a duplicate‑values condition
            int conditionIdx = cfCollection.AddCondition(FormatConditionType.DuplicateValues);
            FormatCondition duplicateCondition = cfCollection[conditionIdx];

            // Create a style with a light orange solid fill
            Style orangeStyle = workbook.CreateStyle();
            orangeStyle.Pattern = BackgroundType.Solid;
            orangeStyle.ForegroundColor = Color.FromArgb(255, 255, 200); // light orange

            // Apply the style to the condition
            duplicateCondition.Style = orangeStyle;

            // Save the workbook
            string outputFile = "DuplicateValuesHighlight.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}