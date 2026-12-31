using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to work with.
        string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

        // If the file does not exist, create a sample workbook with a few shapes.
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"File \"{workbookPath}\" not found. Creating a sample workbook with shapes.");

            try
            {
                Workbook sampleWb = new Workbook();
                Worksheet ws = sampleWb.Worksheets[0];
                ws.Name = "SampleSheet";

                // Add a rectangle shape.
                Shape rect = ws.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 1, 0, 0, 100, 80);
                rect.Name = "MyRectangle";

                // Add a textbox shape.
                int tbIndex = ws.TextBoxes.Add(5, 2, 120, 60);
                TextBox tb = ws.TextBoxes[tbIndex];
                tb.Name = "MyTextBox";
                tb.Text = "Hello Aspose.Cells";

                // Add a picture shape (use a tiny embedded PNG if not present).
                string imgPath = "sample.png";
                if (!File.Exists(imgPath))
                {
                    // 1x1 red pixel PNG (base64 encoded).
                    const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
                    byte[] pngBytes = Convert.FromBase64String(base64Png);
                    File.WriteAllBytes(imgPath, pngBytes);
                }

                int picIndex = ws.Pictures.Add(8, 3, imgPath);
                Picture pic = ws.Pictures[picIndex];
                pic.Name = "MyPicture";

                // Save the sample workbook.
                sampleWb.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved as \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while creating sample workbook: {ex.Message}");
                return;
            }
        }

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(workbookPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
            return;
        }

        // Iterate through each worksheet.
        foreach (Worksheet worksheet in workbook.Worksheets)
        {
            Console.WriteLine($"\nWorksheet: {worksheet.Name}");
            ShapeCollection shapes = worksheet.Shapes;

            if (shapes == null || shapes.Count == 0)
            {
                Console.WriteLine("  No shapes found on this worksheet.");
                continue;
            }

            // List each shape.
            for (int i = 0; i < shapes.Count; i++)
            {
                try
                {
                    Shape shape = shapes[i];

                    // Shape name (fallback if empty).
                    string shapeName = string.IsNullOrEmpty(shape.Name) ? $"Shape_{i}" : shape.Name;

                    // Use the runtime type name as the shape type.
                    string shapeType = shape.GetType().Name;

                    // Absolute coordinates (row/column indices are zero‑based).
                    int upperRow = shape.UpperLeftRow;
                    int upperColumn = shape.UpperLeftColumn;

                    // Width and height in pixels.
                    int width = (int)shape.Width;
                    int height = (int)shape.Height;

                    Console.WriteLine($"  Shape #{i + 1}");
                    Console.WriteLine($"    Name      : {shapeName}");
                    Console.WriteLine($"    Type      : {shapeType}");
                    Console.WriteLine($"    Position  : Row {upperRow}, Column {upperColumn}");
                    Console.WriteLine($"    Size (px) : Width = {width}, Height = {height}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing shape #{i + 1}: {ex.Message}");
                }
            }
        }

        Console.WriteLine("\nShape enumeration completed.");
    }
}