// Title: How to refresh linked ListBox and ComboBox shapes after changing their source cells with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells update ListBox selection after modifying linked cell value | Refresh ComboBox shape linked to a cell in an Excel workbook using Aspose.Cells | Aspose.Cells worksheet.Shapes.UpdateSelectedValue to sync form controls with cell data | Programmatically change a linked cell and refresh shape controls in Aspose.Cells .NET | Example of using SetLinkedCell and UpdateSelectedValue for ListBox in Aspose.Cells
// Tags: Aspose.Cells UpdateSelectedValue API | refresh linked ListBox shape C# | sync ComboBox selection with cell Aspose.Cells | worksheet.Shapes.UpdateSelectedValue usage | Excel form control refresh Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RefreshLinkedShapesDemo
{
    // Demonstrates creating a workbook, adding ListBox and ComboBox shapes linked to cell ranges, modifying the linked cell values, and calling UpdateSelectedValue on individual shapes or all worksheet shapes to refresh the displayed selections before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "RefreshLinkedShapesDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 2. Populate source data that will be used by the shape controls
                // ------------------------------------------------------------
                // Input range for the ListBox (A1:A5)
                for (int i = 0; i < 5; i++)
                {
                    cells[i, 0].PutValue($"Item {i + 1}");
                }

                // Linked cell that will hold the selected index/value (B1)
                const string linkedCellAddress = "B1";

                // ------------------------------------------------------------
                // 3. Add a ListBox shape and configure it
                // ------------------------------------------------------------
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape listBoxShape = worksheet.Shapes.AddListBox(0, 0, 0, 0, 150, 120);
                // Set the range that provides the list items
                listBoxShape.SetInputRange("$A$1:$A$5", false, false);
                // Set the cell that will receive the selected value
                listBoxShape.SetLinkedCell($"${linkedCellAddress}", false, true);

                // ------------------------------------------------------------
                // 4. Set an initial value in the linked cell and refresh the shape
                // ------------------------------------------------------------
                cells[linkedCellAddress].PutValue(2); // Select "Item 2"
                // Update the ListBox selection based on the linked cell value
                listBoxShape.UpdateSelectedValue();

                // Verify the selection programmatically (optional)
                ListBox listBox = (ListBox)listBoxShape;
                Console.WriteLine($"After first update, ListBox selected index: {listBox.SelectedIndex} (expected 1)");

                // ------------------------------------------------------------
                // 5. Change the linked cell value again and refresh
                // ------------------------------------------------------------
                cells[linkedCellAddress].PutValue(4); // Select "Item 4"
                // You can refresh a single shape or all shapes in the worksheet
                // Here we demonstrate both approaches:
                // a) Refresh only this shape
                listBoxShape.UpdateSelectedValue();

                // b) Refresh all shapes in the worksheet (useful when many controls exist)
                // worksheet.Shapes.UpdateSelectedValue();

                // Verify the new selection
                Console.WriteLine($"After second update, ListBox selected index: {listBox.SelectedIndex} (expected 3)");

                // ------------------------------------------------------------
                // 6. Add a ComboBox shape to demonstrate the same concept
                // ------------------------------------------------------------
                Shape comboBoxShape = worksheet.Shapes.AddComboBox(6, 0, 0, 0, 150, 30);
                comboBoxShape.SetInputRange("$A$1:$A$5", false, false);
                comboBoxShape.SetLinkedCell("$B$2", false, true);
                cells["B2"].PutValue(1); // Select "Item 1"
                comboBoxShape.UpdateSelectedValue();

                // ------------------------------------------------------------
                // 7. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
