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

            // Add a generic ToggleButton ActiveX control
            // Parameters: ControlType, topRow, top (pixel offset), leftColumn, left (pixel offset), width, height
            Shape shape = worksheet.Shapes.AddActiveXControl(
                ControlType.ToggleButton, // type of control
                1, 0,                    // upper left row index and vertical pixel offset
                1, 0,                    // upper left column index and horizontal pixel offset
                100, 30);                // width and height in pixels

            // Retrieve the specific ToggleButton control instance
            ToggleButtonActiveXControl toggleButton = shape.ActiveXControl as ToggleButtonActiveXControl;
            if (toggleButton == null)
            {
                Console.WriteLine("Failed to obtain the ToggleButtonActiveXControl instance.");
                return;
            }

            // Set the default state (checked) and some optional properties
            toggleButton.Value = CheckValueType.Checked;   // default state
            toggleButton.Caption = "Toggle Me";            // visible text on the button
            toggleButton.IsEnabled = true;                // allow interaction
            toggleButton.IsVisible = true;                // ensure it is visible

            // Save the workbook to a file
            const string outputPath = "ToggleButtonDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}