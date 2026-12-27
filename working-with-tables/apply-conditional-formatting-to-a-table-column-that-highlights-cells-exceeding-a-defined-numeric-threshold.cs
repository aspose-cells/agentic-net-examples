using System;
using System.Drawing;
using Aspose.Cells;

namespace ConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const double threshold = 50.0;

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Header
                cells["B1"].PutValue("Sales");

                // Sample numeric values
                double[] sampleValues = { 23.5, 67.0, 45.2, 89.3, 12.0, 55.5 };
                for (int i = 0; i < sampleValues.Length; i++)
                {
                    // Data starts at row 2 (index 1) in column B (index 1)
                    cells[i + 1, 1].PutValue(sampleValues[i]);
                }

                // Add a conditional formatting rule to column B (B2:B7)
                int cfIndex = worksheet.ConditionalFormattings.Add();
                // The collection returned is a FormatConditionCollection
                FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

                // Define the range for the conditional formatting
                CellArea area = new CellArea
                {
                    StartRow = 1,      // B2
                    StartColumn = 1,   // Column B
                    EndRow = sampleValues.Length, // B7 (index 6)
                    EndColumn = 1
                };
                cfCollection.AddArea(area);

                // Add a condition: Cell value greater than the threshold
                int conditionIndex = cfCollection.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterThan,
                    threshold.ToString(),
                    null);

                // Set the style for the condition
                FormatCondition condition = cfCollection[conditionIndex];
                Style style = workbook.CreateStyle();
                style.ForegroundColor = Color.LightCoral;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // Auto-fit the column for better visibility
                worksheet.AutoFitColumn(1);

                // Save the workbook
                string outputPath = "ConditionalFormatting_Threshold.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}