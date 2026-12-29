using System;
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
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample numeric data in column A (A1:A10)
            for (int i = 0; i < 10; i++)
            {
                cells[i, 0].PutValue(i + 1); // Values 1 through 10
            }

            // Add a conditional formatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Define the cell area that the conditional formatting will apply to (A1:A10)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add an Icon Set condition
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.IconSet);
            FormatCondition condition = cfCollection[conditionIndex];

            // Configure the icon set (read‑only IconSet property returns an object that can be modified)
            IconSet iconSet = condition.IconSet;
            iconSet.Type = IconSetType.Arrows3;   // Use the three‑arrow icon set
            iconSet.ShowValue = true;            // Show the cell value alongside the icon

            // NOTE: Detailed threshold configuration (IconSetCriteria) is omitted
            // because the current Aspose.Cells version does not expose the IconSetCriteria API.
            // The default thresholds will be applied automatically.

            // Define output file path
            string outputPath = "IconSetConditionalFormatting.xlsx";

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as '{outputPath}' with icon set conditional formatting.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}