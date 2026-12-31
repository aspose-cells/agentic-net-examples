using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextboxDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: AsposeCellsTextboxDemo.exe "Your text here"
        /// If no argument is supplied, a default text will be used.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine the text to display in the textbox.
            string textboxText = args.Length > 0 ? args[0] : "Hello, Aspose.Cells!";

            // Define output file name.
            const string outputFile = "TextboxDemo.xlsx";

            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Add a TextBox shape to the worksheet.
                // Parameters: drawing type, upper left row, upper left column,
                // upper left row offset (in pixels), upper left column offset (in pixels),
                // width (in pixels), height (in pixels)
                Shape textBox = sheet.Shapes.AddShape(
                    MsoDrawingType.TextBox,
                    2,          // upper left row (zero‑based)
                    1,          // upper left column (zero‑based)
                    0, 0,       // row and column offsets
                    300, 100);  // width and height

                // 4. Set the displayed text of the textbox.
                textBox.Text = textboxText;

                // Optional: format the textbox (background color, border, etc.).
                textBox.FillFormat.ForeColor = System.Drawing.Color.LightYellow;
                textBox.LineFormat.Weight = 1.0;
                textBox.LineFormat.ForeColor = System.Drawing.Color.DarkGray;

                // 5. Save the workbook to disk.
                workbook.Save(outputFile);

                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
                Console.WriteLine($"Textbox text set to: \"{textboxText}\"");
            }
            catch (Exception ex)
            {
                // Log the exception details to the console.
                Console.Error.WriteLine("An error occurred while creating the workbook or setting the textbox text:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}