using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkToCellDemo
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
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Put an initial value into cell K3 (row index 2, column index 10).
                // -----------------------------------------------------------------
                const string targetCellName = "K3";
                Cell targetCell = worksheet.Cells[targetCellName];
                targetCell.PutValue("Initial Value");

                // -----------------------------------------------------------------
                // 3. Add a TextBox shape that will display the value of K3.
                //    The AddTextBox method parameters are:
                //    upperLeftRow, top, upperLeftColumn, left, height, width
                // -----------------------------------------------------------------
                int upperLeftRow = 2;      // Row 3 (zero‑based)
                int upperLeftColumn = 10;  // Column K (zero‑based)
                int top = 0;               // Pixels from the top of the cell
                int left = 0;              // Pixels from the left of the cell
                int height = 30;           // Height in pixels
                int width = 150;           // Width in pixels

                Shape textBox = worksheet.Shapes.AddTextBox(
                    upperLeftRow, top,
                    upperLeftColumn, left,
                    height, width);

                // -----------------------------------------------------------------
                // 4. Link the shape's text to cell K3 by assigning a formula.
                //    In Aspose.Cells a shape can contain a formula just like a cell.
                //    The formula must start with '='.
                // -----------------------------------------------------------------
                textBox.Text = $"={targetCellName}";

                // -----------------------------------------------------------------
                // 5. Save the workbook – the shape now shows the value of K3.
                // -----------------------------------------------------------------
                string firstFile = "ShapeLinkedToCell.xlsx";
                workbook.Save(firstFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{firstFile}'. Shape text linked to {targetCellName}.");

                // -----------------------------------------------------------------
                // 6. Change the value of K3, recalculate formulas, and save again.
                //    After recalculation the shape's text updates automatically.
                // -----------------------------------------------------------------
                targetCell.PutValue("Updated Value");
                workbook.CalculateFormula(); // Re‑evaluate all formulas, including the shape's formula.

                string secondFile = "ShapeLinkedToCell_Updated.xlsx";
                workbook.Save(secondFile, SaveFormat.Xlsx);
                Console.WriteLine($"After updating {targetCellName} and recalculating, workbook saved as '{secondFile}'.");
                Console.WriteLine("The textbox shape now reflects the new cell value.");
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