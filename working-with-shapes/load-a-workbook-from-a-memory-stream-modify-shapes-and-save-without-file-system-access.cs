// Title: Modify Excel auto‑shapes in memory using Aspose.Cells for .NET without writing to disk
// Common Searches: how to change shape size and position in an Excel workbook loaded from a MemoryStream using Aspose.Cells C# | Aspose.Cells C# load workbook from stream edit auto shape properties then save to stream | update rectangle shape text and add oval shape in memory with Aspose.Cells .NET | read and write Excel file entirely in memory while manipulating drawing objects Aspose.Cells | C# example for modifying shapes in an in‑memory XLSX using Aspose.Cells
// Tags: Aspose.Cells shape manipulation in memory | memory stream workbook loading Aspose.Cells | XLSX stream save Aspose.Cells | auto‑shape property update Aspose.Cells C# | programmatic oval shape addition Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates an XLSX workbook in a MemoryStream, adds a rectangle auto‑shape, reloads the workbook from that stream, updates each shape's name, size, text, and position (or adds an oval shape if none exist), and finally saves the modified workbook to a second MemoryStream, demonstrating full in‑memory processing with Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a sample workbook in memory and add a rectangle shape.
            // ------------------------------------------------------------
            Workbook originalWorkbook = new Workbook();
            Worksheet originalSheet = originalWorkbook.Worksheets[0];

            // Add a rectangle auto‑shape (row 1, column 1) with initial size.
            Shape shape = originalSheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // shape type
                1,   // upper left row (zero‑based)
                1,   // upper left column (zero‑based)
                0,   // upper left row offset (pixels)
                0,   // upper left column offset (pixels)
                150, // width (pixels)
                80   // height (pixels)
            );
            shape.Name = "OriginalShape";
            shape.Text = "Hello Aspose!";

            // Save the original workbook to a memory stream (XLSX format)
            using (MemoryStream originalStream = new MemoryStream())
            {
                originalWorkbook.Save(originalStream, SaveFormat.Xlsx);
                originalStream.Position = 0; // Reset stream for reading

                // ------------------------------------------------------------
                // 2. Load the workbook from the memory stream.
                // ------------------------------------------------------------
                Workbook loadedWorkbook = new Workbook(originalStream);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // ------------------------------------------------------------
                // 3. Modify existing shapes (or add one if none exist).
                // ------------------------------------------------------------
                if (loadedSheet.Shapes.Count == 0)
                {
                    // No shapes found – add a new oval shape
                    Shape newShape = loadedSheet.Shapes.AddAutoShape(
                        AutoShapeType.Oval, // oval is the correct enum value
                        2, 2, 0, 0, 200, 120);
                    newShape.Name = "AddedShape";
                    newShape.Text = "New Shape";
                }
                else
                {
                    // Iterate and modify each shape
                    foreach (Shape s in loadedSheet.Shapes)
                    {
                        try
                        {
                            s.Name = "ModifiedShape";
                            s.Width = 200;
                            s.Height = 120;
                            s.Text = "Updated by code";

                            // Move shape to row 4, column 4 (zero‑based)
                            s.Placement = PlacementType.FreeFloating;
                            s.UpperLeftRow = 4;
                            s.UpperLeftColumn = 4;
                        }
                        catch (Exception exShape)
                        {
                            Console.WriteLine($"Shape modification error: {exShape.Message}");
                        }
                    }
                }

                // ------------------------------------------------------------
                // 4. Save the modified workbook to another memory stream.
                // ------------------------------------------------------------
                using (MemoryStream modifiedStream = new MemoryStream())
                {
                    loadedWorkbook.Save(modifiedStream, SaveFormat.Xlsx);
                    Console.WriteLine($"Modified workbook size: {modifiedStream.Length} bytes");

                    // Demonstrate that the stream can be read back.
                    modifiedStream.Position = 0;
                    Workbook verifyWorkbook = new Workbook(modifiedStream);
                    Worksheet verifySheet = verifyWorkbook.Worksheets[0];
                    Console.WriteLine($"Number of shapes after modification: {verifySheet.Shapes.Count}");
                    foreach (Shape s in verifySheet.Shapes)
                    {
                        Console.WriteLine($"Shape Name: {s.Name}, Text: {s.Text}, Row: {s.UpperLeftRow}, Column: {s.UpperLeftColumn}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
