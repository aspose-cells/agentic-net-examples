using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AutoFitTextboxDemo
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

                // Add a textbox shape at cell B2 (row index 1, column index 1)
                TextBox textbox = worksheet.Shapes.AddTextBox(1, 1, 0, 0, 100, 200);

                // Set the text content
                textbox.Text = "This is a very long piece of text that should cause the textbox to expand automatically when AutoSize is enabled. " +
                               "Aspose.Cells provides the AutoSize property on the TextBox shape to achieve this.";

                // Enable auto‑size (use whichever property is available in the current version)
                var autoSizeProp = textbox.GetType().GetProperty("AutoSize") ?? textbox.GetType().GetProperty("IsAutoSize");
                if (autoSizeProp != null && autoSizeProp.CanWrite)
                {
                    autoSizeProp.SetValue(textbox, true);
                }

                // Formatting
                textbox.Font.Name = "Calibri";
                textbox.Font.Size = 12;
                textbox.Font.Color = Color.Black;

                // Optional: set line and fill colors via the base Shape properties if needed
                // textbox.Line.Color = Color.DarkGray;
                // textbox.FillColor = Color.LightYellow;

                // Save the workbook
                string outputPath = "AutoFitTextbox.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook or configuring the textbox:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}