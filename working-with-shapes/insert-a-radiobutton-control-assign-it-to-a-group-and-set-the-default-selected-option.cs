using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a GroupBox that will contain the radio buttons
            // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
            GroupBox groupBox = sheet.Shapes.AddGroupBox(2, 0, 2, 0, 120, 200);
            groupBox.Text = "Select an option";

            // Add three radio buttons
            RadioButton rb1 = (RadioButton)sheet.Shapes.AddRadioButton(4, 0, 3, 0, 20, 150);
            rb1.Text = "Option 1";
            rb1.LinkedCell = "$B$1";

            RadioButton rb2 = (RadioButton)sheet.Shapes.AddRadioButton(6, 0, 3, 0, 20, 150);
            rb2.Text = "Option 2";
            rb2.LinkedCell = "$B$1";

            RadioButton rb3 = (RadioButton)sheet.Shapes.AddRadioButton(8, 0, 3, 0, 20, 150);
            rb3.Text = "Option 3";
            rb3.LinkedCell = "$B$1";

            // Ensure the radio buttons are placed inside the GroupBox (FreeFloating placement)
            rb1.Placement = PlacementType.FreeFloating;
            rb2.Placement = PlacementType.FreeFloating;
            rb3.Placement = PlacementType.FreeFloating;

            // Set the default selected option (first radio button)
            rb1.IsChecked = true;

            // Output information to the console
            Console.WriteLine("Default selected radio button: " + rb1.Text);
            Console.WriteLine("Option indices within the group:");
            Console.WriteLine($"  {rb1.Text} index = {rb1.GetOptionIndex()}");
            Console.WriteLine($"  {rb2.Text} index = {rb2.GetOptionIndex()}");
            Console.WriteLine($"  {rb3.Text} index = {rb3.GetOptionIndex()}");

            // Save the workbook
            string outputPath = "RadioButtonGroupDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}