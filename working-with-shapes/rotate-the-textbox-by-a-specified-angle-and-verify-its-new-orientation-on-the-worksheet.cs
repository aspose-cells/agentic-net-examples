using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RotateTextboxDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define the output file name
                const string outputFile = "RotatedTextbox.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a textbox shape to the worksheet
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, height, width
                Shape textbox = sheet.Shapes.AddTextBox(2, 2, 0, 0, 100, 200);

                // Set the text displayed in the textbox
                textbox.Text = "Rotated Text";

                // Specify the rotation angle (in degrees). Positive values rotate clockwise.
                const double rotationAngle = 45.0;
                textbox.RotationAngle = rotationAngle;

                // Save the workbook with the rotated textbox
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved to '{outputFile}'. Textbox rotation set to {rotationAngle} degrees.");

                // -----------------------------------------------------------------
                // Verification step: reload the workbook and read back the rotation
                // -----------------------------------------------------------------
                if (File.Exists(outputFile))
                {
                    Workbook loadedWorkbook = new Workbook(outputFile);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                    // Retrieve the first shape (the textbox we added)
                    Shape loadedTextbox = loadedSheet.Shapes[0];

                    // Read its rotation angle and text
                    double loadedAngle = loadedTextbox.RotationAngle;
                    string loadedText = loadedTextbox.Text;

                    Console.WriteLine($"Loaded shape is a TextBox with text: \"{loadedText}\"");
                    Console.WriteLine($"Loaded rotation angle: {loadedAngle} degrees");

                    // Simple validation
                    if (Math.Abs(loadedAngle - rotationAngle) < 0.001)
                    {
                        Console.WriteLine("Verification succeeded: Rotation angle matches the expected value.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: Rotation angle does not match the expected value.");
                    }
                }
                else
                {
                    Console.WriteLine($"Verification failed: File '{outputFile}' was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}