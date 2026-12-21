// Title: Update a linked cell and refresh a ListBox shape programmatically with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set linked cell value and refresh ListBox shape | How to change ListBox selection using a linked cell in Aspose.Cells | C# example for calling UpdateSelectedValue on a ListBox shape after cell edit | Synchronize worksheet cell and ListBox control in an Aspose.Cells workbook | Refresh ListBox shape after modifying its linked cell value in .NET
// Tags: listbox shape updateselectedvalue method | linked cell synchronization with listbox shape | programmatic listbox selection in Aspose.Cells | refresh shape after worksheet cell update | aspnet workbook listbox linked cell example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a workbook, fills A1:A6, adds a ListBox shape linked to cell A12, sets the linked cell value, calls UpdateSelectedValue to reflect the selection, changes the cell again, refreshes the shape a second time, prints selection details, and saves the file as LinkedShapeDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the ListBox input range (A1:A6)
            for (int i = 0; i < 6; i++)
            {
                worksheet.Cells[i, 0].PutValue(i + 1); // Cells[0,0] = A1, etc.
            }

            // Add a ListBox shape to the worksheet
            // Parameters: upper left row, upper left column, top offset, left offset, height, width
            Shape listBoxShape = worksheet.Shapes.AddListBox(2, 0, 2, 0, 130, 130);

            // Define the input range for the ListBox and the linked cell
            // Input range: A1:A6, not a named range, not a table
            listBoxShape.SetInputRange("$A$1:$A$6", false, false);
            // Linked cell: A12, update the linked cell when selection changes, and treat it as a cell (not a range)
            listBoxShape.SetLinkedCell("$A$12", false, true);

            // Cast the shape to ListBox to access ListBox‑specific members
            ListBox listBox = (ListBox)listBoxShape;

            // Set an initial value in the linked cell (select option 3)
            worksheet.Cells["A12"].PutValue(3);
            // Refresh the shape so it reflects the linked cell value
            listBoxShape.UpdateSelectedValue();

            // Verify the selection after the first update
            Console.WriteLine($"Initial linked cell value: {worksheet.Cells["A12"].Value}");
            Console.WriteLine($"ListBox selected index (zero‑based): {listBox.SelectedIndex}");
            Console.WriteLine($"Is option 3 selected? {listBox.IsSelected(2)}");

            // Change the linked cell value to select a different option (option 5)
            worksheet.Cells["A12"].PutValue(5);
            // Refresh the shape again
            listBoxShape.UpdateSelectedValue();

            // Verify the selection after the second update
            Console.WriteLine($"Updated linked cell value: {worksheet.Cells["A12"].Value}");
            Console.WriteLine($"ListBox selected index (zero‑based): {listBox.SelectedIndex}");
            Console.WriteLine($"Is option 5 selected? {listBox.IsSelected(4)}");

            // Save the workbook to disk
            string outputPath = "LinkedShapeDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
