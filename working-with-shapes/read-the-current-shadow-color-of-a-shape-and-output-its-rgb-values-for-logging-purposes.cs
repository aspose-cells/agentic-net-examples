// Title: How to read a shape's shadow color and log its RGB values with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get shadow color of a worksheet shape | retrieve RGB components of shape shadow effect using Aspose.Cells | log shape shadow color values from an Excel file in .NET | read CellsColor of shape shadow in an Aspose.Cells workbook | extract shadow effect color from Excel shape with Aspose.Cells API
// Tags: shape shadow color extraction Aspose.Cells | retrieve shadow effect RGB Aspose.Cells | read CellsColor from shape shadow .NET | log shape shadow properties C# | Excel shape shadow color reading Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook, accesses the first shape on the first worksheet, reads its ShadowEffect.Color (a CellsColor that wraps a System.Drawing.Color), and writes the Red, Green, Blue components and the ARGB integer to the console. If the workbook does not exist, a sample workbook with a rectangle shape and a SteelBlue shadow is created and saved.
class Program
{
    static void Main()
    {
        // Path to the workbook that contains the shape.
        const string workbookPath = "sample.xlsx";

        // Ensure a workbook with at least one shape exists.
        if (!File.Exists(workbookPath))
        {
            CreateSampleWorkbook(workbookPath);
            Console.WriteLine($"Sample workbook created at '{workbookPath}'.");
        }

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(workbookPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Get the first worksheet.
        Worksheet sheet = workbook.Worksheets[0];

        // Verify that the worksheet contains at least one shape.
        if (sheet.Shapes.Count == 0)
        {
            Console.WriteLine("No shapes found in the worksheet.");
            return;
        }

        // Retrieve the first shape (you can adjust the index as needed).
        Shape shape = sheet.Shapes[0];

        // Access the shadow effect of the shape.
        ShadowEffect shadow = shape.ShadowEffect;

        // The Color property of ShadowEffect is a CellsColor object.
        CellsColor cellsColor = shadow.Color;

        if (cellsColor == null)
        {
            Console.WriteLine("The shape does not have a shadow color defined.");
            return;
        }

        // CellsColor wraps a System.Drawing.Color instance.
        Color sysColor = cellsColor.Color;

        // Output the RGB components.
        Console.WriteLine("Shadow Color (RGB):");
        Console.WriteLine($"  Red   : {sysColor.R}");
        Console.WriteLine($"  Green : {sysColor.G}");
        Console.WriteLine($"  Blue  : {sysColor.B}");

        // Optionally, also output the ARGB integer value for completeness.
        Console.WriteLine($"Shadow Color (ARGB integer): 0x{sysColor.ToArgb():X8}");
    }

    /// <param name="path">File path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string path)
    {
        // Create a new workbook.
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Add a rectangle shape.
        // Parameters: upper left row, upper left column, upper left offsetX, upper left offsetY, width, height
        Shape rect = ws.Shapes.AddRectangle(1, 0, 0, 0, 150, 80);

        // Configure a shadow effect with a distinct color.
        ShadowEffect shadow = rect.ShadowEffect;
        shadow.PresetType = PresetShadowType.OffsetBottom; // any preset
        shadow.Distance = 10;
        shadow.Blur = 20;
        shadow.Transparency = 0.3;
        shadow.Size = 1.0;

        // Create a CellsColor instance and assign a System.Drawing.Color.
        CellsColor shadowColor = wb.CreateCellsColor();
        shadowColor.Color = Color.FromArgb(255, 70, 130, 180); // SteelBlue
        shadow.Color = shadowColor;

        // Save the workbook.
        wb.Save(path);
    }
}
