// Title: How to lock a TextBox shape in an Excel worksheet to stop moving or resizing using Aspose.Cells for .NET
// Common Searches: C# code to prevent moving a textbox shape in an Excel file with Aspose.Cells | make a textbox immutable in Excel UI using Aspose.Cells .NET | apply object protection to a worksheet while keeping cells editable in Aspose.Cells | set IsLocked on a shape and protect objects in generated Excel workbooks | lock shapes in Excel files created with Aspose.Cells for .NET
// Tags: IsLocked property shape Aspose.Cells | worksheet object protection Aspose.Cells | lock textbox shape Excel .NET | disable shape resizing Aspose.Cells | protect objects without locking cells Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LockTextboxExample
{
    // The example creates a workbook, adds a TextBox shape, sets its IsLocked property to true, protects the worksheet for objects only, and saves the file as LockedTextbox.xlsx, ensuring the textbox cannot be moved or resized in Excel.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default XLSX format)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Add a textbox shape to the worksheet
                // Parameters: drawing type, upper left row, upper left column,
                // upper left row offset (in pixels), upper left column offset (in pixels),
                // height (in pixels), width (in pixels)
                Shape textbox = sheet.Shapes.AddShape(
                    MsoDrawingType.TextBox,   // TextBox shape
                    2,                        // Upper left row
                    1,                        // Upper left column
                    0,                        // Row offset
                    0,                        // Column offset
                    200,                      // Height
                    300);                     // Width

                // Set some text for demonstration
                textbox.Text = "Locked TextBox";

                // Lock the shape so that users cannot move or resize it in the UI
                // Use the IsLocked property available in Aspose.Cells.
                textbox.IsLocked = true;

                // Protect the worksheet for objects. This enforces the Locked setting.
                // Use ProtectionType.Objects to protect only objects (shapes) without affecting cells.
                sheet.Protect(ProtectionType.Objects);

                // Save the workbook to a file
                string outputPath = "LockedTextbox.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The textbox is locked and cannot be moved or resized in Excel UI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
