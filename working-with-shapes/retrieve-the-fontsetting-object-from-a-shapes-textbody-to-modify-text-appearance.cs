using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace FontSettingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook = null;
            try
            {
                // Load an existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("No input file found. Created a new workbook.");
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one shape. If none, add a rectangle shape.
                Shape shape;
                if (sheet.Shapes.Count > 0)
                {
                    shape = sheet.Shapes[0];
                    Console.WriteLine($"Using existing shape of type {shape.AutoShapeType}.");
                }
                else
                {
                    // Add a rectangle shape at row 2, column 2 with width/height of 150 pixels.
                    shape = sheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                    Console.WriteLine("Added a new rectangle shape.");
                }

                // Access the TextBody of the shape (FontSettingCollection)
                FontSettingCollection textBody = shape.TextBody;

                // Set some initial text if the shape is empty
                if (string.IsNullOrEmpty(textBody?.Text))
                {
                    textBody.Text = "Aspose Cells FontSetting Demo";
                    Console.WriteLine("Initialized shape text.");
                }

                // Display current text
                Console.WriteLine($"Current Text: \"{textBody.Text}\"");

                // Retrieve the first FontSetting object (index 0)
                FontSetting fontSetting = textBody[0];

                // Modify the appearance of the text via the FontSetting's Font property
                fontSetting.Font.IsBold = true;
                fontSetting.Font.IsItalic = true;
                fontSetting.Font.Size = 18;               // Font size in points
                fontSetting.Font.Color = Color.DarkBlue;  // Text color
                fontSetting.Font.Name = "Calibri";        // Font family

                Console.WriteLine("Modified FontSetting of the first text run:");
                Console.WriteLine($"  Bold   : {fontSetting.Font.IsBold}");
                Console.WriteLine($"  Italic : {fontSetting.Font.IsItalic}");
                Console.WriteLine($"  Size   : {fontSetting.Font.Size}");
                Console.WriteLine($"  Color  : {fontSetting.Font.Color}");
                Console.WriteLine($"  Name   : {fontSetting.Font.Name}");

                // Optionally, format a specific range of characters using the collection's Format method.
                // Here we format characters 0-5 (the word "Aspose") to be red and underlined.
                Style style = workbook.CreateStyle();
                style.Font.Color = Color.Red;
                style.Font.Underline = FontUnderlineType.Single; // Correct enum usage

                StyleFlag flag = new StyleFlag
                {
                    FontColor = true,
                    FontUnderline = true
                };

                // Apply the style to the first 6 characters (0 based index, length 6)
                textBody.Format(0, 6, style.Font, flag);
                Console.WriteLine("Applied additional formatting to the first 6 characters.");

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}