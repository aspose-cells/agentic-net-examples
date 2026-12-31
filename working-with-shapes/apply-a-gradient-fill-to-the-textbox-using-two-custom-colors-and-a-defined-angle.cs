using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GradientTextboxDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a TextBox shape to the worksheet
                // Parameters: type, upperLeftRow, upperLeftColumn, top, left, width, height
                Shape textBox = worksheet.Shapes.AddShape(
                    MsoDrawingType.TextBox,
                    2,    // upperLeftRow
                    0,    // upperLeftColumn
                    2,    // top
                    0,    // left
                    300,  // width
                    100   // height
                );

                // Set the text inside the textbox
                textBox.Text = "Gradient Filled TextBox";

                // Configure the fill format for a two‑color gradient
                FillFormat fill = textBox.Fill;
                fill.FillType = FillType.Gradient;

                // Define custom colors
                Color startColor = Color.FromArgb(255, 255, 128, 0); // Orange
                Color endColor   = Color.FromArgb(255, 0, 128, 255); // Light Blue

                // Apply the two‑color gradient (horizontal left‑to‑right)
                fill.SetTwoColorGradient(startColor, endColor, GradientStyleType.Horizontal, 1);

                // Optional: set a border so the textbox is clearly visible
                textBox.Line.Weight = 1.0;
                // Some versions expose a Color property; attempt to set it safely
                try
                {
                    // If the property exists, this will succeed; otherwise it will be ignored
                    textBox.Line.GetType().GetProperty("Color")?.SetValue(textBox.Line, Color.Black);
                }
                catch
                {
                    // Ignore any errors related to setting the border color
                }

                // Save the workbook to a file
                string outputPath = "GradientTextboxDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}