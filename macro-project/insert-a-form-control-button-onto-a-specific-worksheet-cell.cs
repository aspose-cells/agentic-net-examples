// Title: Add a Form Control button to a specific worksheet cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add form control button to cell B2 | How to link an Excel button to a macro and a cell with Aspose.Cells | Set MoveAndSize placement for a button shape in Aspose.Cells | Define button height and width in pixels when creating a form control with Aspose.Cells | Assign a macro name to a button in an Aspose.Cells workbook
// Tags: form control button insertion Aspose.Cells C# | link button to cell A1 Aspose.Cells | assign macro MyMacro to Excel button Aspose.Cells | button placement MoveAndSize Aspose.Cells | set button dimensions pixels Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertFormControlButton
{
    // This C# example creates a new workbook, adds a Form Control button to cell B2 with a custom size, sets its caption, links it to cell A1, assigns the macro name "MyMacro", configures MoveAndSize placement, and saves the file as FormControlButtonDemo.xlsx using Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Optional: put some text in the cell where the button will be linked
                sheet.Cells["B2"].PutValue("Button Clicked");

                // Define the position and size of the button (in pixels)
                int upperLeftRow = 2;      // zero‑based row index
                int upperLeftColumn = 1;   // zero‑based column index
                int lowerRightRow = upperLeftRow;
                int lowerRightColumn = upperLeftColumn;
                int height = 30;
                int width = 100;

                // Add a Form Control button to the worksheet
                Button button = sheet.Shapes.AddButton(
                    upperLeftRow, upperLeftColumn,
                    lowerRightRow, lowerRightColumn,
                    height, width);

                // Set button properties
                button.Text = "Run Macro";
                button.LinkedCell = "A1";               // Cell that will receive the button's result
                button.MacroName = "MyMacro";           // Name of the macro to run (if any)
                button.Placement = PlacementType.MoveAndSize; // Move/size with cells
                button.AlternativeText = "Click to execute MyMacro";

                // Save the workbook to an Excel file
                string outputPath = "FormControlButtonDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
