// Title: Add a button control at cell D5, assign a macro name, and set MoveAndSize placement using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add button shape to cell D5 | assign VBA macro to button shape with Aspose.Cells .NET | configure button placement MoveAndSize in Aspose.Cells workbook | set button text to 'Run Macro' using Aspose.Cells drawing API | save workbook as XLSX after inserting button in Aspose.Cells
// Tags: AddButton shape Aspose.Cells C# | assign macro to button shape Aspose.Cells | button placement MoveAndSize Aspose.Cells | button text Run Macro Aspose.Cells | save workbook XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsButtonMacroDemo
{
    // Demonstrates creating a new workbook, inserting a button shape at cell D5 with specified size, naming the button, setting its displayed text, assigning a macro name, configuring the placement to move and size with cells, and saving the file as an XLSX workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Insert a Button control at cell D5
                // ------------------------------------------------------------
                // Aspose.Cells uses zero‑based indexes for rows and columns.
                // Cell D5 => Row index 4 (5th row), Column index 3 (4th column)
                // The AddButton method signature:
                // AddButton(int upperLeftRow, int top, int upperLeftColumn, int left, int height, int width)
                // 'top' and 'left' are pixel offsets from the upper‑left corner of the cell.
                // We'll use 0 offset for both and a reasonable size for the button.
                int upperLeftRow = 4;   // D5 row
                int upperLeftColumn = 3; // D5 column
                int topOffset = 0;
                int leftOffset = 0;
                int buttonHeight = 30; // pixels
                int buttonWidth = 80;  // pixels

                // Add the button shape to the worksheet
                Shape buttonShape = worksheet.Shapes.AddButton(
                    upperLeftRow,
                    topOffset,
                    upperLeftColumn,
                    leftOffset,
                    buttonHeight,
                    buttonWidth);

                // Assign a name to the button (optional but helpful)
                buttonShape.Name = "MyButton";

                // Set the text displayed on the button
                buttonShape.Text = "Run Macro";

                // ------------------------------------------------------------
                // Assign a macro name to the button
                // ------------------------------------------------------------
                // The macro must exist in the workbook's VBA project.
                // For demonstration we simply set the name; the macro itself
                // is not created here.
                buttonShape.MacroName = "MyMacro()";

                // Optionally set the placement so the button moves with cells
                buttonShape.Placement = PlacementType.MoveAndSize;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "ButtonMacroDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Button placed at D5 with macro name '{buttonShape.MacroName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
