using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextBoxTagReplacer
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - path to the input Excel file
            // args[1] - path to the output Excel file
            // args[2] - dynamic title to replace <TAG_1>
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: TextBoxTagReplacer <input.xlsx> <output.xlsx> <title>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string dynamicTitle = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume the TextBox is on the first worksheet; adjust if needed
                Worksheet worksheet = workbook.Worksheets[0];

                // Find the TextBox named "HeaderBox"
                TextBox targetBox = null;
                foreach (TextBox tb in worksheet.TextBoxes)
                {
                    // The Name property is inherited from Shape
                    if (tb.Name != null && tb.Name.Equals("HeaderBox", StringComparison.OrdinalIgnoreCase))
                    {
                        targetBox = tb;
                        break;
                    }
                }

                if (targetBox == null)
                {
                    Console.WriteLine("Error: TextBox with name \"HeaderBox\" was not found in the worksheet.");
                    return;
                }

                // Replace the placeholder <TAG_1> with the dynamic title
                if (string.IsNullOrEmpty(targetBox.Text))
                {
                    Console.WriteLine("Warning: The found TextBox is empty. Setting its text to the dynamic title.");
                    targetBox.Text = dynamicTitle;
                }
                else
                {
                    string updatedText = targetBox.Text.Replace("<TAG_1>", dynamicTitle);
                    targetBox.Text = updatedText;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Success: Workbook saved to \"{outputPath}\" with updated TextBox content.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}