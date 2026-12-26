using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsDropdownChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "DropdownChartDemo.xlsx";

            try
            {
                // Ensure the output directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Prepare sample data for the chart categories (A2:A6)
                // ------------------------------------------------------------
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 1, 0].PutValue(months[i]); // Column A (index 0)
                }

                // ------------------------------------------------------------
                // 2. Prepare a list of values that will appear in the dropdown
                //    (placed in column F, rows 2‑6)
                // ------------------------------------------------------------
                double[] dropdownValues = { 10, 30, 50, 70, 90 };
                for (int i = 0; i < dropdownValues.Length; i++)
                {
                    cells[i + 1, 5].PutValue(dropdownValues[i]); // Column F (index 5)
                }

                // ------------------------------------------------------------
                // 3. Add a ComboBox (dropdown list) shape to the worksheet
                // ------------------------------------------------------------
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                ComboBox comboBox = sheet.Shapes.AddComboBox(0, 0, 0, 0, 150, 30);
                comboBox.Placement = PlacementType.FreeFloating;
                comboBox.Top = 5;    // pixels from the top of the sheet
                comboBox.Left = 500; // pixels from the left of the sheet

                // Set the range that supplies the list items
                comboBox.InputRange = "F2:F6";

                // The cell that will receive the selected value (C2)
                comboBox.LinkedCell = "C2";

                // Optional: give the ComboBox a name
                comboBox.Name = "ValueSelector";

                // ------------------------------------------------------------
                // 4. Create a column chart that uses the selected value
                // ------------------------------------------------------------
                // Add a chart shape (Column chart) at a convenient location
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the chart title
                chart.Title.Text = "Selected Value Chart";

                // Define the categories (X‑axis) – months in column A
                const string categoryRange = "A2:A6";

                // Populate D2:D6 with formulas that reference the linked cell C2
                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 1, 3].Formula = "=C2"; // Column D (index 3)
                }

                // Add the series: values from D2:D6, categories from A2:A6
                chart.NSeries.Add("D2:D6", true);
                // Set categories for the series (if supported by the used version)
                // Some older versions may not expose CategoryData; this line is optional.
                // chart.NSeries[0].CategoryData = categoryRange;

                // ------------------------------------------------------------
                // 5. Recalculate formulas so that the chart reflects the initial selection
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file, change the dropdown value, and the chart will update accordingly.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}