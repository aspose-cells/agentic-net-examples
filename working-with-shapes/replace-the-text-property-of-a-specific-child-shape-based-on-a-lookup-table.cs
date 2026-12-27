using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Lookup table: key = current text, value = new text
            var lookup = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "OldText1", "NewText1" },
                { "OldText2", "NewText2" }
                // add more entries as required
            };

            // Iterate through all shapes on the worksheet and replace matching text
            foreach (Shape shape in worksheet.Shapes)
            {
                // Some shapes may not contain text; skip null or empty values
                string currentText = shape.Text;
                if (string.IsNullOrEmpty(currentText))
                    continue;

                if (lookup.TryGetValue(currentText, out string newText))
                {
                    shape.Text = newText;
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}