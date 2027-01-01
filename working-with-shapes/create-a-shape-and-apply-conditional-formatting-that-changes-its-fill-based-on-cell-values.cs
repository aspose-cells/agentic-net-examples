using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate some sample numeric data in column B (B2:B6).
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Score");
                int[] scores = { 30, 55, 70, 45, 90 };
                for (int i = 0; i < scores.Length; i++)
                {
                    cells[i + 2, 0].PutValue($"Item {i + 1}"); // Column A
                    cells[i + 2, 1].PutValue(scores[i]);      // Column B
                }

                // -----------------------------------------------------------------
                // 3. Add a rectangle shape anchored to cell B2.
                //    The shape will be used to demonstrate conditional fill.
                // -----------------------------------------------------------------
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                ShapeCollection shapes = sheet.Shapes;
                RectangleShape rect = shapes.AddRectangle(1, 0, 1, 0, 80, 200);
                rect.Name = "ScoreIndicator";

                // Set an initial fill (will be overridden by conditional logic later)
                rect.Fill.FillType = FillType.Solid;
                rect.Fill.SolidFill.Color = Color.LightGray;

                // -----------------------------------------------------------------
                // 4. Create conditional formatting rules on the score cells (B2:B6).
                //    - If the value is greater than or equal to 70 → Green fill.
                //    - If the value is less than 70               → Red fill.
                // -----------------------------------------------------------------
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

                // Define the area the conditional formatting applies to (B2:B6)
                CellArea area = new CellArea
                {
                    StartRow = 1,
                    EndRow = 5,
                    StartColumn = 1,
                    EndColumn = 1
                };
                cfCollection.AddArea(area);

                // Condition 1: >= 70 → Green background
                int condIdx1 = cfCollection.AddCondition(FormatConditionType.CellValue);
                FormatCondition cond1 = cfCollection[condIdx1];
                cond1.Operator = OperatorType.GreaterThan;
                cond1.Formula1 = "69"; // GreaterThan 69 is equivalent to >=70
                cond1.Style.BackgroundColor = Color.LightGreen;

                // Condition 2: < 70 → Red background
                int condIdx2 = cfCollection.AddCondition(FormatConditionType.CellValue);
                FormatCondition cond2 = cfCollection[condIdx2];
                cond2.Operator = OperatorType.LessThan;
                cond2.Formula1 = "70";
                cond2.Style.BackgroundColor = Color.LightCoral;

                // -----------------------------------------------------------------
                // 5. Recalculate the workbook (necessary if formulas are involved;
                //    here it simply ensures the conditional formatting is ready).
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Apply the same logic to the shape's fill.
                //    The fill colour is based on the average score of B2:B6.
                // -----------------------------------------------------------------
                double sum = 0;
                for (int r = 1; r <= 5; r++)
                {
                    sum += cells[r, 1].DoubleValue;
                }
                double average = sum / 5.0;

                if (average >= 70)
                {
                    rect.Fill.SolidFill.Color = Color.LightGreen;
                }
                else
                {
                    rect.Fill.SolidFill.Color = Color.LightCoral;
                }

                // Write the average into the sheet for reference.
                cells["D1"].PutValue("Average Score");
                cells["D2"].PutValue(average);
                // Apply number format (two decimal places) to D2
                Style avgStyle = workbook.CreateStyle();
                avgStyle.Number = 2; // two decimal places
                cells["D2"].SetStyle(avgStyle);

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "ShapeConditionalFormattingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}