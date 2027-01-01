using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

namespace ActiveXComboBoxUpdateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate a range that will be used as the ComboBox list source
                //    A2:A4 will contain three items
                sheet.Cells["A2"].PutValue("Item One");
                sheet.Cells["A3"].PutValue("Item Two");
                sheet.Cells["A4"].PutValue("Item Three");

                // 3. Add an ActiveX ComboBox control to the sheet
                //    Parameters: ControlType, upperLeftRow, upperLeftColumn,
                //                upperLeftRowOffset, upperLeftColumnOffset, width, height
                Shape shape = sheet.Shapes.AddActiveXControl(
                    ControlType.ComboBox,   // ComboBox type
                    1, 0,                  // upper left row, column (zero‑based)
                    0, 0,                  // row offset, column offset
                    120, 30);              // width, height in points

                // 4. Cast the generic ActiveXControl to the specific ComboBoxActiveXControl
                ComboBoxActiveXControl comboBox = shape.ActiveXControl as ComboBoxActiveXControl;
                if (comboBox == null)
                {
                    Console.WriteLine("Failed to create ComboBox ActiveX control.");
                    return;
                }

                // 5. Configure the ComboBox
                comboBox.ListFillRange = "A2:A4";   // Source list
                comboBox.LinkedCell = "B1";         // Cell that will reflect the selected value

                // 6. Update the ComboBox value to a custom string
                string customValue = "Custom Item";
                comboBox.Value = customValue;

                // 7. Verify the change programmatically
                //    a) Read back the Value property
                string valueFromControl = comboBox.Value?.ToString() ?? string.Empty;

                //    b) Read the linked cell value (should be the same as the control's value)
                string valueFromLinkedCell = sheet.Cells["B1"].StringValue;

                // 8. Output verification results
                Console.WriteLine($"Expected Value : {customValue}");
                Console.WriteLine($"Control Value  : {valueFromControl}");
                Console.WriteLine($"Linked Cell    : {valueFromLinkedCell}");

                bool isControlMatch = string.Equals(customValue, valueFromControl, StringComparison.Ordinal);
                bool isCellMatch = string.Equals(customValue, valueFromLinkedCell, StringComparison.Ordinal);

                Console.WriteLine($"Control value matches expected? {(isControlMatch ? "Yes" : "No")}");
                Console.WriteLine($"Linked cell matches expected? {(isCellMatch ? "Yes" : "No")}");

                // 9. Save the workbook to verify the result visually if needed
                string outputPath = "ActiveXComboBoxUpdated.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}