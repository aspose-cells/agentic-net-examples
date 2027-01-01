using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UnlockTextboxDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: UnlockTextboxDemo.exe <input.xlsx> <output.xlsx> [textboxName]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string targetName = args.Length >= 3 ? args[2] : null; // optional name filter

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Work with the first worksheet (adjust as needed)
            Worksheet sheet = workbook.Worksheets[0];

            // Unprotect the worksheet if it is protected
            if (sheet.IsProtected)
            {
                try
                {
                    sheet.Unprotect(); // No password assumed
                    Console.WriteLine("Worksheet was protected – it has been unprotected.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Unable to unprotect worksheet: {ex.Message}");
                }
            }

            // Locate the target textbox shape
            Shape targetShape = null;
            for (int i = 0; i < sheet.Shapes.Count; i++)
            {
                Shape shape = sheet.Shapes[i];

                // Identify textbox by checking if it contains text
                if (!string.IsNullOrEmpty(shape.Text))
                {
                    if (string.IsNullOrEmpty(targetName) ||
                        shape.Name.Equals(targetName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetShape = shape;
                        break;
                    }
                }
            }

            if (targetShape == null)
            {
                Console.WriteLine(string.IsNullOrEmpty(targetName)
                    ? "No textbox shape found in the worksheet."
                    : $"No textbox named \"{targetName}\" found in the worksheet.");
                return;
            }

            // Adjust position and size as a demonstration
            try
            {
                // 1 point = 12700 EMU; using 9525 EMU approximates 0.75 point for demonstration
                targetShape.Left += 20 * 9525;   // Move 20 points to the right
                targetShape.Width += 30 * 9525; // Increase width by 30 points
                Console.WriteLine($"Textbox \"{targetShape.Name}\" position and size have been adjusted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to modify position/size: {ex.Message}");
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}