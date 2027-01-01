using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data in column A (A1:A5)
            for (int i = 0; i < 5; i++)
            {
                worksheet.Cells[i, 0].PutValue($"Item {i + 1}");
            }

            // Define the range that will be used as the input list for the ListBox
            string inputRange = "$A$1:$A$5";

            // Create a ListBox shape
            // Parameters: upper left row, upper left column, top, left, width, height (in pixels)
            Shape listBoxShape = worksheet.Shapes.AddListBox(2, 0, 2, 0, 150, 100);
            // Set the input range (source of items)
            listBoxShape.SetInputRange(inputRange, false, false);
            // Set the linked cell where the selected index/value will be stored
            // We'll use cell B1 as the linked cell
            string linkedCell = "$B$1";
            listBoxShape.SetLinkedCell(linkedCell, false, true);

            // Cast the shape to ListBox to access ListBox‑specific members
            ListBox listBox = (ListBox)listBoxShape;

            // Helper method to display the current selection state
            void ShowSelection(string step)
            {
                // Update the shape's selected value from the linked cell
                listBoxShape.UpdateSelectedValue();

                // Determine which index is selected (zero‑based)
                int selectedIndex = listBox.SelectedIndex;
                string selectedItem = selectedIndex >= 0 && selectedIndex < 5
                    ? worksheet.Cells[selectedIndex, 0].StringValue
                    : "None";

                Console.WriteLine($"{step}: Linked cell {linkedCell} = {worksheet.Cells["B1"].Value}");
                Console.WriteLine($"          SelectedIndex = {selectedIndex}");
                Console.WriteLine($"          SelectedItem  = {selectedItem}");
                Console.WriteLine();
            }

            // Initial state: set linked cell to 2 (which corresponds to the third item)
            worksheet.Cells["B1"].PutValue(3); // ListBox expects 1‑based index for linked cell
            ShowSelection("After initial linked cell set");

            // Change linked cell to 5 (fifth item)
            worksheet.Cells["B1"].PutValue(5);
            ShowSelection("After changing linked cell to 5");

            // Change linked cell to an invalid value (e.g., 0) to see how it behaves
            worksheet.Cells["B1"].PutValue(0);
            ShowSelection("After setting linked cell to 0 (invalid)");

            // Demonstrate updating the linked cell from the shape selection
            // Select the second item programmatically
            listBox.SelectedIndex = 1; // zero‑based index
            // Apply the selection back to the linked cell
            listBoxShape.UpdateSelectedValue();
            Console.WriteLine("After programmatically selecting second item and updating linked cell:");
            Console.WriteLine($"          Linked cell {linkedCell} = {worksheet.Cells["B1"].Value}");
            Console.WriteLine();

            // Save the workbook to verify the shapes are persisted
            string outputPath = "ShapeLinkDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}