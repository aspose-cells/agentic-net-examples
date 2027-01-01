// Title: How to remove an ActiveX CommandButton from an Excel worksheet and verify its absence using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove ActiveX CommandButton from worksheet | Verify no ActiveX controls remain in worksheet Shapes collection after deletion | C# code to delete ActiveX control and check Shapes collection with Aspose.Cells | Remove ActiveX control from shape and confirm ActiveXControl property is null Aspose.Cells | Aspose.Cells example for iterating worksheet shapes to detect ActiveX controls
// Tags: remove ActiveX control Aspose.Cells .NET | ActiveX CommandButton deletion worksheet | validate shape ActiveXControl null Aspose.Cells | iterate worksheet shapes Aspose.Cells C# | save workbook after ActiveX removal Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

namespace RemoveActiveXControlDemo
{
    // The example creates a workbook, adds an ActiveX CommandButton shape, removes the control with RemoveActiveXControl, checks that the shape's ActiveXControl property is null, iterates through all worksheet shapes to ensure no ActiveX controls remain, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "RemovedActiveXControlDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add an ActiveX CommandButton control to the worksheet
                // Parameters: ControlType, upper left row, upper left column,
                // upper left row offset, upper left column offset, width, height
                Shape activeXShape = worksheet.Shapes.AddActiveXControl(
                    ControlType.CommandButton,
                    2, 2,   // upper left row/column
                    0, 0,   // row/column offsets in pixels
                    120, 30 // width and height in points
                );

                Console.WriteLine("ActiveX CommandButton added. Shape index: " + worksheet.Shapes.IndexOf(activeXShape));

                // Verify that the shape indeed contains an ActiveX control
                if (activeXShape.ActiveXControl == null)
                {
                    Console.WriteLine("ERROR: The added shape does not contain an ActiveX control as expected.");
                    return;
                }

                // 3. Remove the ActiveX control from the shape
                activeXShape.RemoveActiveXControl();
                Console.WriteLine("ActiveX control removed from the shape.");

                // 4. Verify that the shape no longer has an ActiveX control
                if (activeXShape.ActiveXControl != null)
                {
                    Console.WriteLine("ERROR: ActiveX control still present after removal.");
                }
                else
                {
                    Console.WriteLine("Verification passed: Shape.ActiveXControl is null.");
                }

                // 5. Verify that no shape in the worksheet's Shapes collection contains an ActiveX control
                bool anyActiveXFound = false;
                foreach (Shape shape in worksheet.Shapes)
                {
                    if (shape.ActiveXControl != null)
                    {
                        anyActiveXFound = true;
                        Console.WriteLine($"ERROR: Found ActiveX control in shape at index {worksheet.Shapes.IndexOf(shape)}.");
                    }
                }

                if (!anyActiveXFound)
                {
                    Console.WriteLine("Verification passed: No shapes in the worksheet contain an ActiveX control.");
                }

                // 6. Save the workbook to demonstrate the final state
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
