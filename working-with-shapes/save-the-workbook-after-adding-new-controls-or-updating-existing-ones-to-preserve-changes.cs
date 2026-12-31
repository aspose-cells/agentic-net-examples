using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsControlDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "ControlsDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // ------------------------------------------------------------
                // 2. Add a CheckBox control to cell A1
                // ------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, height (pixels), width (pixels)
                int checkBoxRow = 0;      // Row 0 => A1
                int checkBoxColumn = 0;   // Column 0 => A1
                int checkBoxHeight = 20;
                int checkBoxWidth = 120;

                // Add the checkbox and obtain its index
                int checkBoxIndex = sheet.CheckBoxes.Add(checkBoxRow, checkBoxColumn, checkBoxHeight, checkBoxWidth);
                CheckBox checkBox = sheet.CheckBoxes[checkBoxIndex];

                // Set properties (use Value instead of non‑existent Checked)
                checkBox.Value = true;               // Initially checked
                checkBox.LinkedCell = "B1";           // Link state to cell B1
                checkBox.Text = "I accept the terms"; // Display text
                checkBox.Shadow = false;             // No shadow

                // ------------------------------------------------------------
                // 3. Add a ComboBox (shape) control to the sheet
                // ------------------------------------------------------------
                // Populate a range that will serve as the list items
                sheet.Cells["A2"].PutValue("Option 1");
                sheet.Cells["A3"].PutValue("Option 2");
                sheet.Cells["A4"].PutValue("Option 3");

                // AddComboBox signature:
                // AddComboBox(int upperLeftRow, int upperLeftColumn,
                //              int lowerRightRow, int lowerRightColumn,
                //              int height, int width)
                int comboUpperLeftRow = 2;   // Row 2 => C3 (zero‑based)
                int comboUpperLeftColumn = 0;
                int comboLowerRightRow = 2;
                int comboLowerRightColumn = 0;
                int comboHeight = 22;
                int comboWidth = 100;

                ComboBox comboBox = sheet.Shapes.AddComboBox(
                    comboUpperLeftRow,
                    comboUpperLeftColumn,
                    comboLowerRightRow,
                    comboLowerRightColumn,
                    comboHeight,
                    comboWidth);

                // Set properties for the shape‑based ComboBox
                comboBox.LinkedCell = "C1";          // Store selected value in C1
                comboBox.InputRange = "A2:A4";      // Use the range created above
                comboBox.SelectedIndex = 0;         // Select first item by default
                comboBox.DropDownLines = 3;          // Show three lines in dropdown
                comboBox.Text = "Choose an option"; // Placeholder text (optional)

                // ------------------------------------------------------------
                // 4. Update an existing control (change the checkbox text)
                // ------------------------------------------------------------
                // Retrieve the first checkbox again (demonstrates update)
                CheckBox existingCheckBox = sheet.CheckBoxes[0];
                existingCheckBox.Text = "Terms accepted";

                // ------------------------------------------------------------
                // 5. Save the workbook to preserve the added/updated controls
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}