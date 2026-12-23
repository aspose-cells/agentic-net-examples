// Title: Link a TextBox shape to a named range and reflect cell changes using Shape.LinkedCell in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link textbox shape to a named range and update dynamically | How to bind a shape to a named range with Shape.LinkedCell in .NET | Refresh shape text after changing cell value using Aspose.Cells | Create and link a shape to a named range programmatically in C# | Aspose.Cells example for linking shape to named range and saving updated workbook
// Tags: Shape.LinkedCell API Aspose.Cells | named range creation C# Aspose.Cells | bind shape to cell programmatically | dynamic shape text update Excel | save linked shape workbook .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkToCellDemo
{
    // The example creates a new workbook, defines a named range 'MyRange' for cell C3, adds a TextBox shape, links the shape to the named range using the Shape.LinkedCell property, saves the workbook, updates the cell value, recalculates formulas, saves a second workbook, and confirms the shape still reports the linked cell, demonstrating dynamic content updates.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // default Xlsx format
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // -----------------------------------------------------------------
                // 2. Put an initial value into a cell that will be used for the named range
                // -----------------------------------------------------------------
                const string targetCellAddress = "C3";
                Cell targetCell = sheet.Cells[targetCellAddress];
                targetCell.PutValue("Initial Value");

                // -----------------------------------------------------------------
                // 3. Define a named range that refers to the target cell
                // -----------------------------------------------------------------
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRange = workbook.Worksheets.Names[nameIndex];
                // RefersTo must be a valid Excel reference (e.g., =DemoSheet!$C$3)
                myRange.RefersTo = $"={sheet.Name}!${targetCell.Row + 1}${targetCell.Column + 1}";
                Console.WriteLine($"Named range 'MyRange' created, referring to {targetCellAddress}.");

                // -----------------------------------------------------------------
                // 4. Add a TextBox shape to the worksheet
                // -----------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, width, height
                Shape textBox = sheet.Shapes.AddTextBox(2, 2, 4, 4, 200, 50);
                textBox.AlternativeText = "Linked TextBox";
                textBox.Text = "Placeholder"; // initial text (will be overridden by link)

                // -----------------------------------------------------------------
                // 5. Bind the shape to the named range using the LinkedCell property
                // -----------------------------------------------------------------
                try
                {
                    // The LinkedCell property accepts a cell address or a named range.
                    textBox.LinkedCell = "MyRange";
                    Console.WriteLine($"Shape linked to named range. Shape.LinkedCell = {textBox.LinkedCell}");
                }
                catch (Exception linkEx)
                {
                    Console.WriteLine("Failed to link shape to named range:");
                    Console.WriteLine(linkEx.Message);
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook – at this point the shape is linked to the cell.
                // -----------------------------------------------------------------
                const string firstFile = "LinkedShapeDemo.xlsx";
                workbook.Save(firstFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{firstFile}'. Open it in Excel to see the linked shape.");

                // -----------------------------------------------------------------
                // 7. Update the cell value to demonstrate dynamic content update.
                // -----------------------------------------------------------------
                targetCell.PutValue("Updated Value");
                workbook.CalculateFormula(); // recalculate if needed
                Console.WriteLine($"Cell {targetCellAddress} value changed to: {targetCell.StringValue}");

                // -----------------------------------------------------------------
                // 8. Save the workbook again – the shape will now reflect the new cell value when opened.
                // -----------------------------------------------------------------
                const string updatedFile = "LinkedShapeDemo_Updated.xlsx";
                workbook.Save(updatedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{updatedFile}'. Open it in Excel to see the updated shape content.");

                // -----------------------------------------------------------------
                // 9. Verify that the shape still reports the same linked cell.
                // -----------------------------------------------------------------
                Console.WriteLine($"After update, Shape.LinkedCell = {textBox.LinkedCell}");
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
