// Title: Create a rectangle shape linked to a dynamic named range and auto‑adjust it with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add rectangle shape that follows a dynamic named range | how to set shape placement to MoveAndSize for expanding named range in Aspose.Cells | C# example of using OFFSET formula to create a dynamic range and bind a shape in Excel | verify shape position updates after adding rows with Aspose.Cells | link Excel shape to a named range programmatically using Aspose.Cells .NET
// Tags: add rectangle shape with MoveAndSize placement Aspose.Cells | dynamic named range OFFSET formula Aspose.Cells | bind shape to first cell of named range Aspose.Cells | auto adjust shape size on data expansion Aspose.Cells | recalculate formulas to refresh named range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace DynamicShapeExample
{
    // The example creates a new workbook, defines a dynamic named range "DataRange" using an OFFSET formula, adds a rectangle shape anchored to the range's first cell, sets its Placement to MoveAndSize, expands the data by inserting additional rows, recalculates formulas so the named range updates, and demonstrates that the shape automatically moves and resizes before saving both the initial and final Excel files.
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate column A with a header and some initial data.
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Header");
                for (int i = 2; i <= 5; i++)
                {
                    cells[$"A{i}"].PutValue($"Item {i - 1}");
                }

                // -----------------------------------------------------------------
                // 3. Define a dynamic named range "DataRange" that expands as
                //    rows are added to column A.
                //    Formula: =OFFSET(Sheet1!$A$2,0,0,COUNTA(Sheet1!$A:$A)-1,1)
                // -----------------------------------------------------------------
                int nameIndex = workbook.Worksheets.Names.Add("DataRange");
                Name dataRange = workbook.Worksheets.Names[nameIndex];
                dataRange.RefersTo = "=OFFSET(Sheet1!$A$2,0,0,COUNTA(Sheet1!$A:$A)-1,1)";

                // Retrieve the range object to obtain its start cell.
                Aspose.Cells.Range range = workbook.Worksheets.GetRangeByName("DataRange");
                Console.WriteLine($"Initial named range address: {range.RefersTo}");

                // -----------------------------------------------------------------
                // 4. Add a rectangle shape anchored to the first cell of the range.
                //    Set Placement to MoveAndSize so the shape follows range changes.
                // -----------------------------------------------------------------
                Shape shape = worksheet.Shapes.AddRectangle(
                    range.FirstRow,   // upper left row
                    0,                // top offset (points)
                    range.FirstColumn,// upper left column
                    0,                // left offset (points)
                    30,               // height (points)
                    200);             // width (points)

                shape.Name = "DataShape";
                shape.Placement = PlacementType.MoveAndSize;
                shape.Text = "Dynamic Range Shape";

                // Output initial shape position and size.
                Console.WriteLine($"Initial shape UpperLeftRow: {shape.UpperLeftRow}, UpperLeftColumn: {shape.UpperLeftColumn}");
                Console.WriteLine($"Initial shape Height: {shape.Height}, Width: {shape.Width}");

                // Save the workbook after initial creation.
                string initialFile = "DynamicShapeInitial.xlsx";
                workbook.Save(initialFile);
                Console.WriteLine($"Saved initial workbook to '{Path.GetFullPath(initialFile)}'.");

                // -----------------------------------------------------------------
                // 5. Expand the data range by adding more rows to column A.
                // -----------------------------------------------------------------
                for (int i = 6; i <= 10; i++)
                {
                    cells[$"A{i}"].PutValue($"Item {i - 1}");
                }

                // Recalculate formulas so that the dynamic named range updates.
                workbook.CalculateFormula();

                // Retrieve the updated range.
                Aspose.Cells.Range updatedRange = workbook.Worksheets.GetRangeByName("DataRange");
                Console.WriteLine($"Updated named range address: {updatedRange.RefersTo}");

                // -----------------------------------------------------------------
                // 6. Verify that the shape has automatically moved/size‑adjusted.
                // -----------------------------------------------------------------
                Console.WriteLine($"After expansion shape UpperLeftRow: {shape.UpperLeftRow}, UpperLeftColumn: {shape.UpperLeftColumn}");
                Console.WriteLine($"After expansion shape Height: {shape.Height}, Width: {shape.Width}");

                // Save the final workbook.
                string finalFile = "DynamicShapeUpdated.xlsx";
                workbook.Save(finalFile);
                Console.WriteLine($"Saved final workbook to '{Path.GetFullPath(finalFile)}'.");

                Console.WriteLine("Processing completed. Check the generated Excel files.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
