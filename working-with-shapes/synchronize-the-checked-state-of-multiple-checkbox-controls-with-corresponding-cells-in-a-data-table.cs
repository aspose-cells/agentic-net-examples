using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsCheckBoxSync
{
    /// <summary>
    /// Demonstrates synchronization between worksheet cells and checkbox shapes.
    /// </summary>
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            try
            {
                // Create a new workbook and populate data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Header row.
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Selected");

                // Add sample rows (Item 1‑5) with initial unchecked state.
                for (int row = 1; row <= 5; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Item {row}");
                    sheet.Cells[row, 1].PutValue(false); // column B (index 1)
                }

                // Add a CheckBox shape for each data row (column C).
                const int checkBoxColumn = 2; // column C (zero‑based)
                const int checkBoxHeight = 20;
                const int checkBoxWidth = 100;

                // Keep a mapping between the shape and its linked cell for later sync.
                var checkBoxToCellMap = new Dictionary<CheckBox, Cell>();

                for (int row = 1; row <= 5; row++)
                {
                    // Add a checkbox shape at the desired location.
                    int cbIndex = sheet.CheckBoxes.Add(row, checkBoxColumn, checkBoxHeight, checkBoxWidth);
                    CheckBox cb = sheet.CheckBoxes[cbIndex];

                    // Link the checkbox to the logical cell in column B of the same row.
                    string linkedCellAddress = $"B{row + 1}";
                    cb.LinkedCell = linkedCellAddress;

                    // Initialize visual state from the cell value.
                    bool isChecked = sheet.Cells[row, 1].BoolValue;
                    cb.CheckedValue = isChecked ? CheckValueType.Checked : CheckValueType.UnChecked;

                    // Store mapping for later synchronization (optional, shown for clarity).
                    checkBoxToCellMap[cb] = sheet.Cells[row, 1];
                }

                // Example: change some cell values programmatically and sync checkboxes.
                sheet.Cells["B2"].PutValue(true);   // Row 2 -> checked
                sheet.Cells["B4"].PutValue(true);   // Row 4 -> checked

                // Synchronize checkboxes with their linked cells.
                foreach (var kvp in checkBoxToCellMap)
                {
                    CheckBox cb = kvp.Key;
                    Cell linkedCell = kvp.Value;
                    cb.CheckedValue = linkedCell.BoolValue ? CheckValueType.Checked : CheckValueType.UnChecked;
                }

                // Save the workbook.
                string outputPath = "CheckBoxSyncDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}