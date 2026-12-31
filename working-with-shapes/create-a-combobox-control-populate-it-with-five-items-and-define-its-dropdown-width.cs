using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsComboBoxDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate five items in cells A1:A5.
                string[] items = { "Item One", "Item Two", "Item Three", "Item Four", "Item Five" };
                for (int i = 0; i < items.Length; i++)
                {
                    // Cells are zero‑based; row i, column 0 corresponds to A(i+1).
                    worksheet.Cells[i, 0].PutValue(items[i]);
                }

                // Add a ComboBox shape to the worksheet.
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height (pixel), width (pixel)
                // We'll place it starting at row 1 (zero‑based) and column 2 (C column) with a modest size.
                int topRow = 1;          // Row index where the combo box starts (zero‑based)
                int top = 0;            // Vertical offset in pixels
                int leftColumn = 2;     // Column index where the combo box starts (zero‑based)
                int left = 0;           // Horizontal offset in pixels
                int height = 20;        // Height of the combo box in pixels
                int width = 120;        // Initial width of the combo box in pixels

                ComboBox comboBox = worksheet.Shapes.AddComboBox(topRow, top, leftColumn, left, height, width);

                // Define the range that supplies the items for the combo box.
                comboBox.InputRange = "$A$1:$A$5";

                // Optionally set how many items are visible when the drop‑down is opened.
                comboBox.DropDownLines = 5;

                // Define the drop‑down width (the width of the list portion). 
                // For the drawing ComboBox, the Width property controls the overall control width.
                // We'll set it to a larger value to demonstrate the effect.
                comboBox.Width = 200; // Width in pixels

                // Optionally set a linked cell to store the selected value.
                comboBox.LinkedCell = "$B$1";

                // Save the workbook to a file.
                string outputPath = "ComboBoxDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("ComboBox created with five items and a drop‑down width of 200 pixels.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during execution.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}