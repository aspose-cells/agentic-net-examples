// Title: Apply a custom orange outer glow to an inserted picture shape in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to add an outer glow to a picture shape in Excel with Aspose.Cells C# | set glow radius and ARGB color for an inserted image using Aspose.Cells .NET | C# example for applying orange glow effect to a picture shape in a workbook | Aspose.Cells shape formatting: add glow effect to picture in worksheet | adjust glow transparency and size for Excel picture shape via Aspose.Cells API
// Tags: Aspose.Cells picture shape outer glow | C# set glow radius for Excel image shape | apply ARGB color to shape glow effect | Excel workbook insert picture with glow using Aspose.Cells | shape formatting glow effect Aspose.Cells .NET

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GlowPictureDemo
{
    // The example creates a new workbook, inserts a picture into the first worksheet, accesses the picture's GlowEffect, sets a custom ARGB orange color and a 15‑point radius, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // -------------------- Configuration --------------------
            // Path to the picture file that will be inserted.
            const string picturePath = "sample.jpg";

            // Desired glow radius (size) in points.
            const double glowRadius = 15.0; // Example: 15 points

            // Desired glow color as ARGB components.
            const int alpha = 128; // 50% opacity
            const int red   = 255;
            const int green = 165;
            const int blue  = 0;   // Orange glow

            // Output workbook file.
            const string outputFile = "GlowPictureDemo.xlsx";
            // -------------------------------------------------------

            try
            {
                // Verify that the picture file exists.
                if (!File.Exists(picturePath))
                {
                    Console.WriteLine($"Error: Picture file \"{picturePath}\" not found.");
                    return;
                }

                // Create a new workbook and get the first worksheet.
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // Insert the picture using a FileStream (required overload).
                    using (FileStream pictureStream = File.OpenRead(picturePath))
                    {
                        // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, pictureStream
                        Shape pictureShape = sheet.Shapes.AddPicture(2, 2, 0, 0, pictureStream);

                        // Access the GlowEffect of the shape.
                        GlowEffect glow = pictureShape.Glow;

                        // Create a CellsColor for the glow.
                        CellsColor glowColor = workbook.CreateCellsColor();
                        glowColor.Color = Color.FromArgb(alpha, red, green, blue);

                        // Apply glow properties.
                        glow.Color = glowColor;   // Set glow color.
                        glow.Size = glowRadius;   // Set glow radius (size) in points.
                        glow.Transparency = 0.0;  // Fully opaque glow (0.0 = opaque, 1.0 = fully transparent).
                    }

                    // Save the workbook.
                    workbook.Save(outputFile);
                    Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
