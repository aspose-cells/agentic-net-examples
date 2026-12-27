// Title: How to programmatically change a ListBox shape's linked cell from A6 to B6 and verify the selection with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change ListBox linked cell from A6 to B6 | Update ListBox shape linked cell and refresh selection in a .NET workbook | C# code to set a new linked cell for a ListBox shape and read the selected item using Aspose.Cells | Verify ListBox selection after modifying the linked cell with Aspose.Cells | Call UpdateSelectedValue after changing ListBox linked cell in Aspose.Cells for .NET | Example of saving a workbook after altering a ListBox linked cell in Aspose.Cells
// Tags: Aspose.Cells ListBox linked cell manipulation | C# shape linked cell modification Aspose.Cells | UpdateSelectedValue method Aspose.Cells | ListBox selection verification Aspose.Cells | Workbook save with ListBox shape Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedCellShapeDemo
{
    // The example creates a new workbook, adds a ListBox shape, sets its input range and an initial linked cell (A6), assigns a matching value, calls UpdateSelectedValue, checks that the correct item is selected, then changes the linked cell to B6, updates the cell value, calls UpdateSelectedValue again, verifies the new selection, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate sample data for the ListBox input range (A1:A5)
                for (int i = 0; i < 5; i++)
                {
                    // Fill column A with values 1,2,3,4,5
                    cells[i, 0].PutValue(i + 1);
                }

                // 3. Add a ListBox shape to the worksheet
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftPixel, upperLeftPixel2, width, height
                Shape listBoxShape = worksheet.Shapes.AddListBox(2, 0, 2, 0, 130, 130);

                // 4. Configure the ListBox: set the input range and an initial linked cell (A6)
                listBoxShape.SetInputRange("$A$1:$A$5", false, false);
                listBoxShape.SetLinkedCell("$A$6", false, true);

                // Cast to ListBox to access ListBox‑specific members
                ListBox listBox = (ListBox)listBoxShape;

                // 5. Set a value in the initial linked cell (A6) that matches an item in the input range
                // Value 3 corresponds to the third item (index 2)
                cells["A6"].PutValue(3);

                // 6. Update the shape selection based on the linked cell value
                listBoxShape.UpdateSelectedValue();

                // 7. Verify that the correct item is selected
                bool isThirdSelected = listBox.IsSelected(2); // zero‑based index
                Console.WriteLine($"After linking to A6 (value=3): Option 3 selected? {isThirdSelected}");

                // 8. Change the linked cell to B6
                listBoxShape.SetLinkedCell("$B$6", false, true);

                // 9. Put a matching value into B6 (e.g., 4, which is the fourth item in the input range)
                cells["B6"].PutValue(4);

                // 10. Update the shape selection again
                listBoxShape.UpdateSelectedValue();

                // 11. Verify that the fourth item is now selected
                bool isFourthSelected = listBox.IsSelected(3); // index 3 -> fourth item
                Console.WriteLine($"After linking to B6 (value=4): Option 4 selected? {isFourthSelected}");

                // 12. Save the workbook for visual inspection
                string outputPath = "LinkedCellShapeDemo.xlsx";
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
