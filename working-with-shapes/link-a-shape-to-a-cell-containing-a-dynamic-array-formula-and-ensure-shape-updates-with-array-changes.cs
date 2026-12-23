// Title: Synchronize a rectangle shape’s text with a SEQUENCE dynamic array cell using Aspose.Cells for .NET
// Common Searches: aspnet c# link rectangle shape to a cell containing a SEQUENCE dynamic array in Aspose.Cells | how to keep shape text updated when a SEQUENCE spill range changes using Aspose.Cells | refresh dynamic array formulas and synchronize shape content in a .NET workbook | bind a shape to B1 cell with dynamic array and update after recalculation Aspose.Cells | using RefreshDynamicArrayFormulas to update shape text linked to a dynamic array cell
// Tags: shape text binding to cell Aspose.Cells | RefreshDynamicArrayFormulas usage C# | SEQUENCE spill range handling Aspose.Cells | rectangle shape synchronization with workbook cell | update shape after formula recalculation Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkDynamicArrayDemo
{
    // The example creates a workbook, fills column A, inserts a SEQUENCE dynamic array formula in B1, adds a rectangle shape, calculates and refreshes dynamic arrays, and sets the shape's text to B1's value. After modifying the source data, it recalculates, refreshes the spill, updates the shape text to reflect the new B1 value, and saves both the initial and updated workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths to the output files
                const string outputInitial = "DynamicArrayShape_Initial.xlsx";
                const string outputUpdated = "DynamicArrayShape_Updated.xlsx";

                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 2. Populate source data that will be used by the dynamic array
                // ------------------------------------------------------------
                // Fill A1:A5 with numbers 1..5
                for (int i = 0; i < 5; i++)
                {
                    cells[i, 0].PutValue(i + 1); // Column A (index 0)
                }

                // ------------------------------------------------------------
                // 3. Insert a dynamic array formula in B1
                //    Using SEQUENCE to generate a vertical array of the same size as column A
                // ------------------------------------------------------------
                // The formula will spill into B1:B5
                cells["B1"].Formula = "=SEQUENCE(COUNTA(A:A))";

                // ------------------------------------------------------------
                // 4. Add a shape (a rectangle) and display the value of the first cell of the spill range (B1)
                // ------------------------------------------------------------
                // Add a rectangle shape
                Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 1, 1, 1, 1, 150, 30);
                shape.Name = "LinkedShape";

                // Initial formatting
                shape.Text = ""; // Clear any default text
                shape.TextHorizontalAlignment = TextAlignmentType.Center;
                shape.TextVerticalAlignment = TextAlignmentType.Center;
                shape.Font.Color = System.Drawing.Color.Blue;
                shape.Font.Size = 12;

                // ------------------------------------------------------------
                // 5. Calculate formulas, refresh dynamic array spill and set shape text
                // ------------------------------------------------------------
                workbook.CalculateFormula();
                workbook.RefreshDynamicArrayFormulas(true);
                shape.Text = cells["B1"].StringValue; // Show the current value of B1

                // Save the initial workbook
                workbook.Save(outputInitial, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved to '{outputInitial}'.");
                Console.WriteLine($"Shape linked to B1 shows value: {shape.Text}");

                // ------------------------------------------------------------
                // 6. Change source data to demonstrate that the shape updates
                // ------------------------------------------------------------
                // Add two more numbers in column A
                cells[5, 0].PutValue(6);
                cells[6, 0].PutValue(7);

                // Re‑calculate, refresh spill and update shape text
                workbook.CalculateFormula();
                workbook.RefreshDynamicArrayFormulas(true);
                shape.Text = cells["B1"].StringValue; // Update displayed value

                Console.WriteLine("After modifying source data:");
                Console.WriteLine($"New value in B1: {cells["B1"].StringValue}");
                Console.WriteLine($"Shape linked text (should match B1): {shape.Text}");

                // Save the updated workbook
                workbook.Save(outputUpdated, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved to '{outputUpdated}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
