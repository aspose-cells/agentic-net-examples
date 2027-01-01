using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxCloneDemo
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
                // 2. Add a template TextBox to the worksheet.
                //    This TextBox will be used as the source for cloning.
                // -----------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, height (pixels), width (pixels)
                int templateRow = 2;      // Row index (zero‑based)
                int templateColumn = 1;   // Column index (zero‑based)
                int templateHeight = 60;  // Height in pixels
                int templateWidth = 200;  // Width in pixels

                int templateIndex = worksheet.TextBoxes.Add(templateRow, templateColumn, templateHeight, templateWidth);
                TextBox templateTextBox = worksheet.TextBoxes[templateIndex];

                // Set some initial properties for the template TextBox
                templateTextBox.Text = "Template Placeholder";
                templateTextBox.Font.Size = 12;
                templateTextBox.Font.Color = System.Drawing.Color.DarkBlue;
                templateTextBox.Fill.SolidFill.Color = System.Drawing.Color.LightYellow;
                templateTextBox.Line.Weight = 1.5;
                templateTextBox.Line.DashStyle = MsoLineDashStyle.Solid;
                templateTextBox.Placement = PlacementType.FreeFloating;

                // -----------------------------------------------------------------
                // 3. "Clone" the template TextBox by creating a new one and copying properties.
                // -----------------------------------------------------------------
                int clonedIndex = worksheet.TextBoxes.Add(templateRow, templateColumn, templateHeight, templateWidth);
                TextBox clonedTextBox = worksheet.TextBoxes[clonedIndex];

                // Copy visual properties from the template
                clonedTextBox.Font.Size = templateTextBox.Font.Size;
                clonedTextBox.Font.Color = templateTextBox.Font.Color;
                clonedTextBox.Fill.SolidFill.Color = templateTextBox.Fill.SolidFill.Color;
                clonedTextBox.Line.Weight = templateTextBox.Line.Weight;
                clonedTextBox.Line.DashStyle = templateTextBox.Line.DashStyle;
                clonedTextBox.Placement = templateTextBox.Placement;

                // -----------------------------------------------------------------
                // 4. Update the placeholder text of the cloned TextBox.
                // -----------------------------------------------------------------
                clonedTextBox.Text = "Cloned Placeholder Text";

                // -----------------------------------------------------------------
                // 5. Position the cloned TextBox in a new row (5 rows below the original).
                // -----------------------------------------------------------------
                int rowsBelow = 5;
                clonedTextBox.UpperLeftRow = templateTextBox.UpperLeftRow + rowsBelow;
                clonedTextBox.UpperLeftColumn = templateTextBox.UpperLeftColumn;

                // Optionally adjust other visual properties to differentiate it.
                clonedTextBox.Font.Color = System.Drawing.Color.DarkRed;
                clonedTextBox.Fill.SolidFill.Color = System.Drawing.Color.LightCyan;

                // -----------------------------------------------------------------
                // 6. Save the workbook to verify the result.
                // -----------------------------------------------------------------
                string outputPath = "ClonedTextBoxDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}