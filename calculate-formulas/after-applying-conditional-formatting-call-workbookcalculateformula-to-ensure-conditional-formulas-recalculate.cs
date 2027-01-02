using System;
using Aspose.Cells;

namespace ConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(150);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(200);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(120);
                cells["A5"].PutValue("Date");
                cells["B5"].PutValue(180);

                // Add a formula that sums the sales column
                cells["B6"].Formula = "=SUM(B2:B5)";
                // Add a formula that calculates average sales
                cells["B7"].Formula = "=AVERAGE(B2:B5)";

                // Apply conditional formatting: highlight sales above average
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection fcs = sheet.ConditionalFormattings[cfIndex];

                // Define the range to which the conditional formatting applies (B2:B5)
                CellArea area = new CellArea
                {
                    StartRow = 1,   // Row 2 (zero‑based)
                    EndRow = 4,     // Row 5
                    StartColumn = 1, // Column B (zero‑based)
                    EndColumn = 1
                };
                fcs.AddArea(area);

                // Add a condition of type "Expression" where the cell value is greater than the average
                int conditionIndex = fcs.AddCondition(FormatConditionType.Expression);
                FormatCondition condition = fcs[conditionIndex];
                // The expression uses the AVERAGE function on the same range
                condition.Formula1 = "=B2>AVERAGE($B$2:$B$5)";

                // Set the style for cells that meet the condition (light green background)
                Style style = workbook.CreateStyle();
                style.ForegroundColor = System.Drawing.Color.LightGreen;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // At this point the conditional formatting is defined but the workbook has not yet calculated formulas.
                // Force calculation of all formulas in the workbook, which also ensures that any formulas used
                // inside conditional formatting expressions are up‑to‑date.
                workbook.CalculateFormula();

                // Output the calculated values to verify that formulas were evaluated
                Console.WriteLine("Total Sales (B6): " + cells["B6"].StringValue);
                Console.WriteLine("Average Sales (B7): " + cells["B7"].StringValue);

                // Save the workbook to a file for visual inspection (optional)
                string outputPath = "ConditionalFormattingResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}