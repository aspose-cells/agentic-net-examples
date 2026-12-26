using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeWithHyperlinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the collection of shapes on the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Define the position and size of the textbox shape
                int upperLeftRow = 2;      // Row index (zero‑based)
                int top = 0;               // Pixel offset from the top of the row
                int upperLeftColumn = 2;   // Column index (zero‑based)
                int left = 0;              // Pixel offset from the left of the column
                int height = 60;           // Height in pixels
                int width = 200;           // Width in pixels

                // Add a textbox shape
                Shape textBox = shapes.AddTextBox(upperLeftRow, top, upperLeftColumn, left, height, width);

                // Set the displayed text
                textBox.Text = "Click here for additional resources";

                // Set the hyperlink address (Hyperlink property is read‑only, modify its Address)
                textBox.Hyperlink.Address = "https://www.example.com/resources";

                // Optional: format the text (font size and color)
                textBox.Font.Size = 12;
                textBox.Font.Color = Color.Blue;

                // Save the workbook to a file
                string outputPath = "ShapeWithHyperlink.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The textbox shape contains a hyperlink to an external website.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}