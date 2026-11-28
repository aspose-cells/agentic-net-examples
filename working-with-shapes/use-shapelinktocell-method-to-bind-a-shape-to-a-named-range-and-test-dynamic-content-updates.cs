// Title: Link a rectangle shape to a named range and read updated cell values using Shape.LinkedCell in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link rectangle shape to a named range and get cell value | How to use Shape.LinkedCell property to bind a shape to a named range in .NET | Retrieve updated data from a shape linked to a named range with Aspose.Cells | C# example of binding a shape to a named range and handling dynamic cell changes | Aspose.Cells Shape.LinkedCell usage for dynamic content updates
// Tags: Shape.LinkedCell property Aspose.Cells | bind shape to named range C# | rectangle shape linked cell example | dynamic shape content from cell changes .NET | Aspose.Cells named range linking shape

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a workbook, defines a named range "MyRange" (A1:A5), adds a rectangle shape, sets its LinkedCell property to the named range, updates a cell within the range to show the link stays valid, reads the top‑left cell of the linked range via the shape, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // ------------------------------------------------------------
            // 2. Fill some sample data into column A (A1:A5).
            // ------------------------------------------------------------
            for (int i = 0; i < 5; i++)
            {
                // Cells[row, column] – zero based indexes.
                cells[i, 0].PutValue(i + 1); // A1 = 1, A2 = 2, ..., A5 = 5
            }

            // ------------------------------------------------------------
            // 3. Define a named range "MyRange" that refers to A1:A5.
            // ------------------------------------------------------------
            int nameIdx = workbook.Worksheets.Names.Add("MyRange");
            Name myRangeName = workbook.Worksheets.Names[nameIdx];
            // Fully qualified reference (including sheet name) is required.
            myRangeName.RefersTo = "=Sheet1!$A$1:$A$5";

            // ------------------------------------------------------------
            // 4. Add a rectangle shape that will be linked to the named range.
            // ------------------------------------------------------------
            // Parameters: upper left row, upper left column, lower right row, lower right column, width (pixels), height (pixels)
            Shape shape = worksheet.Shapes.AddRectangle(2, 1, 2, 1, 150, 60);
            shape.Name = "LinkedRectangle";
            shape.AlternativeText = "Rectangle linked to MyRange";

            // ------------------------------------------------------------
            // 5. Bind the shape to the named range using the LinkedCell property.
            // ------------------------------------------------------------
            shape.LinkedCell = "MyRange";

            // ------------------------------------------------------------
            // 6. Verify that the shape is linked correctly.
            // ------------------------------------------------------------
            Console.WriteLine($"Shape '{shape.Name}' is linked to: {shape.LinkedCell}");

            // ------------------------------------------------------------
            // 7. Change a value inside the linked range to demonstrate that
            //    the link remains valid and can be used to retrieve updated data.
            // ------------------------------------------------------------
            cells["A3"].PutValue(999);
            Console.WriteLine("Updated cell A3 to 999.");

            // Retrieve the first cell of the linked range via the LinkedCell address.
            // LinkedCell may return a single address (e.g., "$A$1") or a range (e.g., "$A$1:$A$5").
            // For simplicity, we fetch the top‑left cell of the range.
            string linkedAddress = shape.LinkedCell;
            // Remove any leading '$' characters for the Cells indexer.
            string cleanAddress = linkedAddress.Replace("$", string.Empty);
            // If the address contains a colon, take the part before the colon.
            if (cleanAddress.Contains(":"))
                cleanAddress = cleanAddress.Split(':')[0];

            Cell linkedCell = worksheet.Cells[cleanAddress];
            Console.WriteLine($"Value of the first cell in the linked range ({cleanAddress}) is: {linkedCell.Value}");

            // ------------------------------------------------------------
            // 8. Save the workbook to verify the shape and data visually.
            // ------------------------------------------------------------
            string outputPath = "ShapeLinkToCellDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here.
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
