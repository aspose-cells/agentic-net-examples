using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a CheckBox ActiveX control to the worksheet.
            // Parameters: ControlType, topRow, top (pixel offset), leftColumn, left (pixel offset), width, height
            Shape shape = worksheet.Shapes.AddActiveXControl(
                ControlType.CheckBox,
                1,   // upper left row (zero‑based)
                0,   // vertical pixel offset
                1,   // upper left column (zero‑based)
                0,   // horizontal pixel offset
                120, // width in pixels
                30   // height in pixels
            );

            // Verify that the shape actually contains an ActiveX control
            if (shape.ActiveXControl == null)
            {
                Console.WriteLine("The shape does not contain an ActiveX control.");
                return;
            }

            // Cast the generic ActiveXControl to the specific CheckBoxActiveXControl type
            CheckBoxActiveXControl checkBox = shape.ActiveXControl as CheckBoxActiveXControl;
            if (checkBox == null)
            {
                Console.WriteLine("Failed to cast the ActiveXControl to CheckBoxActiveXControl.");
                return;
            }

            // Set some properties on the CheckBox control
            checkBox.Caption = "Accept Terms";
            checkBox.Font.Name = "Arial";
            checkBox.Font.Size = 12;
            checkBox.LinkedCell = "B2"; // Link the control to cell B2

            // Output the properties to the console
            Console.WriteLine($"CheckBox Caption : {checkBox.Caption}");
            Console.WriteLine($"CheckBox Font    : {checkBox.Font.Name}, Size {checkBox.Font.Size}");
            Console.WriteLine($"Linked Cell      : {checkBox.LinkedCell}");

            // Save the workbook to a file
            string outputPath = "ActiveXControlDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}