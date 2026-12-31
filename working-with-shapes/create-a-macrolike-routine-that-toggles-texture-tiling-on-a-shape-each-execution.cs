using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        string filePath = "ToggleTextureTiling.xlsx";

        Workbook workbook;
        Worksheet sheet;
        Shape shape;

        // Load existing workbook if present, otherwise create a new one.
        if (File.Exists(filePath))
        {
            workbook = new Workbook(filePath);
            sheet = workbook.Worksheets[0];

            // Try to reuse the first shape; if none exist, create one.
            if (sheet.Shapes.Count > 0)
            {
                shape = sheet.Shapes[0];
            }
            else
            {
                shape = CreateShape(sheet);
            }
        }
        else
        {
            workbook = new Workbook();
            sheet = workbook.Worksheets[0];
            shape = CreateShape(sheet);
        }

        // Ensure the shape uses a texture fill.
        shape.Fill.FillType = FillType.Texture;
        TextureFill textureFill = shape.Fill.TextureFill;

        // Toggle the IsTiling property.
        bool previousState = textureFill.IsTiling;
        textureFill.IsTiling = !previousState;

        Console.WriteLine($"Texture tiling was {(previousState ? "enabled" : "disabled")}, now set to {(textureFill.IsTiling ? "enabled" : "disabled")}.");

        // Save the workbook.
        workbook.Save(filePath);
        Console.WriteLine($"Workbook saved to: {Path.GetFullPath(filePath)}");
    }

    /// <summary>
    /// Creates a rectangle shape with a built‑in texture and returns it.
    /// </summary>
    static Shape CreateShape(Worksheet sheet)
    {
        // Add a rectangle shape (row, column, rowOffset, columnOffset, width, height).
        Shape rect = sheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 100);

        // Apply a texture fill.
        rect.Fill.FillType = FillType.Texture;
        TextureFill tf = rect.Fill.TextureFill;
        tf.Type = TextureType.BlueTissuePaper; // any built‑in texture
        tf.IsTiling = false; // start with tiling disabled

        return rect;
    }
}