using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsCheckBoxDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the position for the checkbox (B2 cell)
                // Row and column indexes are zero‑based, so B2 => row 1, column 1
                int upperLeftRow = 1;
                int upperLeftColumn = 1;
                int lowerRightRow = 1;
                int lowerRightColumn = 1;
                int height = 20;   // Height in points
                int width = 100;   // Width in points

                // Add a CheckBox shape to the worksheet
                CheckBox checkBox = worksheet.Shapes.AddCheckBox(
                    upperLeftRow,
                    upperLeftColumn,
                    lowerRightRow,
                    lowerRightColumn,
                    height,
                    width);

                // Link the checkbox state to cell B2
                checkBox.LinkedCell = "B2";

                // Set the initial checked state
                checkBox.Value = true;                                 // Boolean state
                checkBox.CheckedValue = CheckValueType.Checked;        // Enum representation

                // Optionally set the text displayed next to the checkbox
                checkBox.Text = "Accept Terms";

                // Save the workbook to a file
                string outputPath = "CheckBoxLinked.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Checkbox is linked to cell B2. Changing the checkbox will update B2 and vice‑versa.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}