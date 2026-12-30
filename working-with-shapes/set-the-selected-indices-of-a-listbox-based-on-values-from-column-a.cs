using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ListBoxSelectionDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to set the selected index(es) of a ListBox control
        /// based on the values present in column A of a worksheet.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and obtain the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();                     // creates an empty workbook
            Worksheet sheet = workbook.Worksheets[0];              // first (and only) sheet

            // -----------------------------------------------------------------
            // 2. Populate column A with sample data.
            // -----------------------------------------------------------------
            string[] departments = { "Sales", "Finance", "MIS", "R&D", "Marketing", "HR" };
            for (int i = 0; i < departments.Length; i++)
            {
                // Cells are 0‑based; we start at row 1 (A2) to leave A1 for a header.
                sheet.Cells[i + 1, 0].PutValue(departments[i]);
            }

            // Optional: add a header in A1.
            sheet.Cells[0, 0].PutValue("Department");

            // -----------------------------------------------------------------
            // 3. Add a ListBox shape to the worksheet.
            // -----------------------------------------------------------------
            // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
            ListBox listBox = sheet.Shapes.AddListBox(1, 0, 1, 0, 120, 200);

            // Configure the ListBox.
            listBox.InputRange = "A2:A7";          // range that supplies the list items
            listBox.LinkedCell = "B1";             // cell that will receive the selected value(s)
            listBox.SelectionType = SelectionType.Multi; // allow multiple selections
            listBox.Placement = PlacementType.FreeFloating;

            // -----------------------------------------------------------------
            // 4. Determine which rows in column A should be selected.
            //    For this example we will select every department that contains
            //    the letter 'i' (case‑insensitive). You can replace this logic
            //    with any condition you need.
            // -----------------------------------------------------------------
            // The ListBox stores the selected indices as zero‑based positions
            // relative to the InputRange. For example, if InputRange = A2:A7,
            // then index 0 corresponds to A2, index 1 to A3, etc.
            System.Collections.Generic.List<int> indicesToSelect = new System.Collections.Generic.List<int>();

            for (int row = 1; row <= departments.Length; row++) // rows 1..6 correspond to A2..A7
            {
                string value = sheet.Cells[row, 0].StringValue;
                if (!string.IsNullOrEmpty(value) && value.IndexOf('i', StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Convert worksheet row to ListBox index (zero‑based)
                    int index = row - 1; // because InputRange starts at A2 (row 1)
                    indicesToSelect.Add(index);
                }
            }

            // -----------------------------------------------------------------
            // 5. Apply the calculated indices to the ListBox.
            //    Aspose.Cells exposes a single SelectedIndex property for
            //    single‑selection mode. For multi‑selection we must use the
            //    SelectedIndices collection via the underlying ActiveX control.
            // -----------------------------------------------------------------
            if (listBox.SelectionType == SelectionType.Multi && indicesToSelect.Count > 0)
            {
                // The ActiveX control behind the ListBox provides a SelectedIndices
                // property that works like a zero‑based integer array.
                var activeX = listBox.ActiveXControl as Aspose.Cells.Drawing.ActiveXControls.ListBoxActiveXControl;
                if (activeX != null)
                {
                    // Clear any previous selections.
                    activeX.Value = string.Empty; // resetting the linked cell clears selection

                    // Build a comma‑separated list of indices (the control expects this format).
                    string indicesCsv = string.Join(",", indicesToSelect);
                    activeX.Value = indicesCsv; // this sets the multi‑selection

                    // Also update the linked cell to reflect the selected items.
                    // The linked cell will contain the concatenated values separated by commas.
                    System.Text.StringBuilder selectedValues = new System.Text.StringBuilder();
                    foreach (int idx in indicesToSelect)
                    {
                        // idx is zero‑based relative to InputRange, so actual worksheet row = idx + 2
                        string cellValue = sheet.Cells[idx + 1, 0].StringValue;
                        if (selectedValues.Length > 0) selectedValues.Append(", ");
                        selectedValues.Append(cellValue);
                    }
                    sheet.Cells["B1"].PutValue(selectedValues.ToString());
                }
                else
                {
                    Console.WriteLine("Unable to cast to ListBoxActiveXControl; falling back to first index.");
                    listBox.SelectedIndex = indicesToSelect[0];
                }
            }
            else if (indicesToSelect.Count > 0)
            {
                // Single‑selection mode – pick the first matching index.
                listBox.SelectedIndex = indicesToSelect[0];
                // Update linked cell with the selected value.
                sheet.Cells["B1"].PutValue(sheet.Cells[indicesToSelect[0] + 1, 0].StringValue);
            }
            else
            {
                Console.WriteLine("No matching values found; no selection applied.");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook to verify the result.
            // -----------------------------------------------------------------
            string outFile = "ListBoxSelectionDemo.xlsx";
            workbook.Save(outFile);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
            Console.WriteLine("Press any key to exit.");
            Console.ReadKey();
        }
    }
}