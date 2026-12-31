using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the input file was not found.");
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure there is at least one TextBox.
            // If none exist, add a new one.
            if (sheet.TextBoxes.Count == 0)
            {
                // Parameters: upper left row, upper left column, height (pixels), width (pixels)
                int textboxIndex = sheet.TextBoxes.Add(2, 1, 160, 200);
                TextBox tb = sheet.TextBoxes[textboxIndex];
                tb.Text = "Original TextBox Content";
                Console.WriteLine("Added a new TextBox at index " + textboxIndex);
            }

            // Choose the TextBox to modify – here we use the first one (index 0)
            TextBox targetBox = sheet.TextBoxes[0];

            // Change its text
            string newText = "Updated Text via Aspose.Cells";
            targetBox.Text = newText;
            Console.WriteLine($"TextBox text changed to: \"{newText}\"");

            // Save the workbook as XLSX
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}