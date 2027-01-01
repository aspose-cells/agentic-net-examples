// Title: Create a multi‑select ListBox shape in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add ListBox shape with multi‑selection and linked cell | How to set input range for ListBox control using Aspose.Cells .NET | Enable multi‑select ListBox in Excel workbook via Aspose.Cells API | Populate ListBox items from A1:A10 range with Aspose.Cells C# | Save Excel file containing a multi‑select ListBox using Aspose.Cells
// Tags: Aspose.Cells ListBox shape creation | multi‑select ListBox configuration Aspose.Cells | ListBox input range assignment Aspose.Cells | ListBox linked cell binding Aspose.Cells | FreeFloating placement for ListBox Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ListBoxDemo
{
    // The example creates a new workbook, writes ten items to cells A1‑A10, adds a ListBox shape, sets its input range to A1:A10, links the selected values to cell B1, enables multi‑selection, applies free‑floating placement, names the control, and saves the file as ListBoxMultiSelectDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Populate ten entries in column A (A1:A10).
                for (int i = 0; i < 10; i++)
                {
                    sheet.Cells[i, 0].PutValue($"Item {i + 1}");
                }

                // Add a ListBox shape.
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height (pixels), width (pixels)
                ListBox listBox = sheet.Shapes.AddListBox(1, 0, 2, 0, 120, 200);

                // Configure the ListBox.
                listBox.InputRange = "A1:A10";          // Range containing ten items.
                listBox.LinkedCell = "B1";              // Cell that will receive the selected value(s).
                listBox.SelectionType = SelectionType.Multi; // Enable multi‑selection mode.

                // Optional visual settings.
                listBox.Placement = PlacementType.FreeFloating;
                listBox.Name = "DemoListBox";

                // Save the workbook.
                string outputPath = "ListBoxMultiSelectDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
