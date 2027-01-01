using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RefreshLinkedShapesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "LinkedShapesRefreshDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Populate sample data that will be used by a ListBox shape
                // ------------------------------------------------------------
                // Fill column A with numbers 1..10
                for (int i = 0; i < 10; i++)
                {
                    worksheet.Cells[i, 0].PutValue(i + 1);
                }

                // ------------------------------------------------------------
                // 3. Add a ListBox shape and configure its input range and linked cell
                // ------------------------------------------------------------
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape listBoxShape = worksheet.Shapes.AddListBox(2, 0, 2, 0, 130, 130);

                // Set the range that provides the list items (A1:A6)
                listBoxShape.SetInputRange("$A$1:$A$6", false, false);

                // Set the cell that will hold the selected value (A12)
                listBoxShape.SetLinkedCell("$A$12", false, true);

                // ------------------------------------------------------------
                // 4. Initialise the linked cell with a value and update the shape selection
                // ------------------------------------------------------------
                worksheet.Cells["A12"].PutValue(3);
                // This updates the ListBox selection according to the linked cell value
                listBoxShape.UpdateSelectedValue();

                // Verify the selection (optional console output)
                ListBox listBox = (ListBox)listBoxShape;
                Console.WriteLine("Initial selection (should be option 3): " + (listBox.IsSelected(2) ? "Correct" : "Incorrect"));

                // ------------------------------------------------------------
                // 5. Change the linked cell value to demonstrate that the shape must be refreshed
                // ------------------------------------------------------------
                worksheet.Cells["A12"].PutValue(7); // value outside the original input range

                // At this point the ListBox still reflects the old selection.
                // Save the workbook – this is where positions can become out‑of‑sync in some scenarios.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // ------------------------------------------------------------
                // 6. Refresh all linked shapes after the save operation
                // ------------------------------------------------------------
                // The ShapeCollection.UpdateSelectedValue method updates every shape that has a linked cell or range.
                worksheet.Shapes.UpdateSelectedValue();

                // Verify that the ListBox now reflects the new linked cell value.
                // Since 7 is not in the input range (A1:A6), no item will be selected.
                Console.WriteLine("After refresh, selection exists: " + (listBox.SelectedIndex >= 0 ? "Yes" : "No"));

                // ------------------------------------------------------------
                // 7. (Optional) Save the workbook again to persist the refreshed state
                // ------------------------------------------------------------
                const string refreshedPath = "LinkedShapesRefreshDemo_Refreshed.xlsx";
                workbook.Save(refreshedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Refreshed workbook saved to '{refreshedPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}