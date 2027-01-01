// Title: Apply conditional formatting to a TextBox linked to a worksheet cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change TextBox fill color based on linked cell value | Copy conditional formatting from a cell to a linked TextBox in Aspose.Cells | Set TextBox background and font color when cell A1 > 50 using Aspose.Cells .NET | Synchronize shape style with cell conditional formatting in Aspose.Cells | How to apply red background and white font to a TextBox driven by cell value in Aspose.Cells
// Tags: conditional formatting linked textbox Aspose.Cells | textbox style synchronization with cell Aspose.Cells | apply cell value rule to shape fill Aspose.Cells | Aspose.Cells .NET copy cell style to TextBox | text box conditional formatting example Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ConditionalFormattingTextBoxDemo
{
    // The example creates a workbook, writes a numeric value to cell A1, adds a TextBox linked to that cell, defines a cell‑value conditional formatting rule (greater than 50) that sets a red background and white font, forces calculation, reads the evaluated cell style, manually copies the background and font colors to the TextBox, and saves the workbook as an XLSX file.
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
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate a cell with a numeric value that will drive the
                //    conditional formatting. Change the value to test different
                //    outcomes (e.g., 30, 75, 120).
                // -----------------------------------------------------------------
                const string linkedCellName = "A1";
                Cell linkedCell = worksheet.Cells[linkedCellName];
                linkedCell.PutValue(75); // Example value > 50

                // -----------------------------------------------------------------
                // 3. Add a TextBox shape and link it to the cell created above.
                //    The TextBox will display the cell's value automatically.
                // -----------------------------------------------------------------
                // Parameters: row, column, width (pixels), height (pixels)
                int textBoxIndex = worksheet.TextBoxes.Add(2, 1, 200, 50);
                TextBox textBox = worksheet.TextBoxes[textBoxIndex];
                textBox.LinkedCell = linkedCellName; // Bind the TextBox to the cell
                textBox.Placement = PlacementType.MoveAndSize; // Move/size with cells
                textBox.Font.Size = 12;
                textBox.Font.IsBold = true;
                textBox.Font.Color = Color.Black;

                // -----------------------------------------------------------------
                // 4. Define a conditional formatting rule on the linked cell.
                //    When the cell value is greater than 50 the background becomes
                //    red and the font becomes white.
                // -----------------------------------------------------------------
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection fcCollection = worksheet.ConditionalFormattings[cfIndex];

                // Apply the rule to the single cell A1
                CellArea area = new CellArea
                {
                    StartRow = linkedCell.Row,
                    EndRow = linkedCell.Row,
                    StartColumn = linkedCell.Column,
                    EndColumn = linkedCell.Column
                };
                fcCollection.AddArea(area);

                // Create a CellValue condition (greater than 50)
                int conditionIndex = fcCollection.AddCondition(FormatConditionType.CellValue);
                FormatCondition condition = fcCollection[conditionIndex];
                condition.Operator = OperatorType.GreaterThan;
                condition.Formula1 = "50";

                // Define the style that will be applied when the condition is true
                condition.Style.BackgroundColor = Color.Red;
                condition.Style.Font.Color = Color.White;

                // -----------------------------------------------------------------
                // 5. Recalculate formulas (if any) and force the conditional
                //    formatting to be evaluated.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Synchronise the TextBox appearance with the cell's style.
                //    Aspose.Cells does not automatically apply conditional formatting
                //    to linked shapes, so we copy the relevant style attributes
                //    manually after evaluation.
                // -----------------------------------------------------------------
                Style evaluatedStyle = linkedCell.GetStyle();

                // Apply background colour if the conditional rule changed it
                if (evaluatedStyle.BackgroundColor != Color.Empty)
                {
                    textBox.Fill.SolidFill.Color = evaluatedStyle.BackgroundColor;
                }

                // Apply font colour if it was changed
                if (evaluatedStyle.Font.Color != Color.Empty)
                {
                    textBox.Font.Color = evaluatedStyle.Font.Color;
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                const string outputPath = "ConditionalFormattingTextBox.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Linked cell '{linkedCellName}' value: {linkedCell.Value}");
                Console.WriteLine($"TextBox fill colour: {textBox.Fill.SolidFill.Color}");
                Console.WriteLine($"TextBox font colour: {textBox.Font.Color}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
