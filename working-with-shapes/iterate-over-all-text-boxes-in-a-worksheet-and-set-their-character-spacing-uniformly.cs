using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextBoxCharacterSpacingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Load workbook if it exists; otherwise create a new one with a sample textbox.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    int tbIdx = ws.TextBoxes.Add(2, 1, 300, 100);
                    TextBox sampleBox = ws.TextBoxes[tbIdx];
                    sampleBox.Text = "Sample text for character spacing.";
                    sampleBox.Font.Name = "Arial";
                    sampleBox.Font.Size = 12;
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Uniform character spacing (kerning) in points.
                const double uniformKerning = 1.5;

                // Iterate over all text boxes and set kerning via TextOptions.
                for (int i = 0; i < worksheet.TextBoxes.Count; i++)
                {
                    TextBox tb = worksheet.TextBoxes[i];

                    // Set kerning (character spacing) using the TextOptions of the shape.
                    tb.TextOptions.Kerning = uniformKerning;

                    // Enable auto‑size for the textbox text.
                    tb.TextBody.TextAlignment.AutoSize = true;

                    Console.WriteLine($"Updated TextBox (Index={i}) with Kerning={uniformKerning}");
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}