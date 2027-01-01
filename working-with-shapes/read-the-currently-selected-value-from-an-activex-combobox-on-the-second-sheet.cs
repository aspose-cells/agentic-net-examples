using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

namespace ActiveXComboBoxReader
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains the ActiveX ComboBox on the second sheet.
            // Ensure the file exists at this location before running the program.
            const string workbookPath = "ComboBoxWorkbook.xlsx";

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            // Verify that the workbook has at least two worksheets.
            if (workbook.Worksheets.Count < 2)
            {
                Console.WriteLine("The workbook does not contain a second worksheet.");
                return;
            }

            // Get the second worksheet (index 1 because collection is zero‑based).
            Worksheet secondSheet = workbook.Worksheets[1];

            // Search for an ActiveX ComboBox control on the second sheet.
            ComboBoxActiveXControl comboBoxControl = null;

            foreach (Shape shape in secondSheet.Shapes)
            {
                // Only shapes that expose an ActiveX control are relevant.
                if (shape.ActiveXControl == null)
                    continue;

                // Check whether the control is a ComboBox.
                if (shape.ActiveXControl is ComboBoxActiveXControl comboBox)
                {
                    comboBoxControl = comboBox;
                    break; // Assuming only one ComboBox is needed.
                }
            }

            if (comboBoxControl == null)
            {
                Console.WriteLine("No ActiveX ComboBox control was found on the second worksheet.");
                return;
            }

            // Retrieve the currently selected value.
            // The Value property holds the text/value of the selected item.
            object selectedValueObj = comboBoxControl.Value;
            string selectedValue = selectedValueObj?.ToString() ?? "(null)";

            Console.WriteLine($"Selected value of the ActiveX ComboBox on sheet \"{secondSheet.Name}\": {selectedValue}");
        }
    }
}