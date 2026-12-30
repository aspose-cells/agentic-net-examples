using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path for the output workbook
        const string outputPath = "FirstShapeEffectDemo.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Add a rectangle shape to the worksheet
            //    Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, height, width
            Shape addedShape = sheet.Shapes.AddRectangle(1, 0, 0, 0, 100, 200);
            addedShape.Name = "DemoRectangle";

            Console.WriteLine($"Added shape: Name={addedShape.Name}, Type={addedShape.Type}");

            // 3. Retrieve the first shape in the worksheet
            if (sheet.Shapes.Count == 0)
            {
                Console.WriteLine("No shapes found in the worksheet.");
                return;
            }

            Shape firstShape = sheet.Shapes[0];
            Console.WriteLine($"First shape retrieved: Name={firstShape.Name}, Type={firstShape.Type}");

            // 4. Modify effect properties of the first shape

            // 4a. Shadow effect
            ShadowEffect shadow = firstShape.ShadowEffect;
            shadow.Angle = 45;          // lighting angle in degrees
            shadow.Distance = 15;       // distance in points
            shadow.Blur = 20;           // blur amount
            shadow.Transparency = 0.3;  // 30% transparent

            // Set a semi‑transparent red shadow color
            CellsColor shadowColor = workbook.CreateCellsColor();
            shadowColor.Argb = (128 << 24) | (255 << 16) | (0 << 8) | 0; // ARGB: 50% alpha, red
            shadow.Color = shadowColor;

            Console.WriteLine("Shadow effect configured (Angle=45, Distance=15, Blur=20, Transparency=0.3).");

            // 4b. Glow effect
            GlowEffect glow = firstShape.Glow;
            CellsColor glowColor = workbook.CreateCellsColor();
            glowColor.Color = System.Drawing.Color.Blue;
            glow.Color = glowColor;
            glow.Size = 12;            // radius in points
            glow.Transparency = 0.2;   // 20% transparent

            Console.WriteLine("Glow effect configured (Color=Blue, Size=12, Transparency=0.2).");

            // 5. Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}