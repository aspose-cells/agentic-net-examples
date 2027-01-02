using System;
using System.Drawing;
using Aspose.Cells;

namespace ConditionalFormattingFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data in column B (B1:B10).
            Cells cells = worksheet.Cells;
            for (int row = 0; row < 10; row++)
            {
                // Example values ranging from 30 to 80.
                double value = 30 + row * 5; // 30,35,40,...,75
                cells[row, 1].PutValue(value); // Column index 1 = column B
            }

            // Define the range to which the conditional formatting will be applied (B1:B10).
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 1,
                EndColumn = 1
            };

            // Add a new Conditional Formatting collection to the worksheet.
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Associate the defined area with this conditional formatting.
            cfCollection.AddArea(area);

            // Add a condition based on a formula (expression). 
            // The formula is evaluated for each cell in the area.
            // Here we highlight cells where the value is greater than 50.
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.Expression);
            FormatCondition condition = cfCollection[conditionIndex];

            // The formula must be written as it would appear in Excel, relative to the top‑left cell of the area.
            // Since the area starts at B1, the formula can reference the current cell with B1.
            condition.Formula1 = "\"B1>50\"";

            // Define the style to apply when the condition is true.
            Style style = condition.Style;
            style.ForegroundColor = Color.Red;
            style.Pattern = BackgroundType.Solid;
            style.Font.Color = Color.White;
            style.Font.IsBold = true;

            // Optional: Recalculate formulas (not needed for this simple numeric data).
            workbook.CalculateFormula();

            // Save the workbook.
            string outputPath = "ConditionalFormattingFormula.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Conditional formatting applied.");
        }
    }
}