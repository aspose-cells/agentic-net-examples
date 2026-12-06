// Title: Apply the workbook theme's hyperlink color to TextBox shape text using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set textbox shape font color to workbook theme hyperlink color | Retrieve theme hyperlink color and style shape text in an Excel file with Aspose.Cells | How to underline and color TextBox shape text with the workbook's hyperlink theme in .NET | Iterate worksheet shapes and apply theme colors to TextBox fonts using Aspose.Cells | C# code example for applying workbook theme hyperlink color to Excel shape text
// Tags: set shape font color from workbook theme Aspose.Cells | apply hyperlink theme color to textbox shape | textbox shape styling Aspose.Cells .NET | retrieve workbook theme color C# | underline shape text Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook (creating one if it does not exist), obtains the Hyperlink color defined in the workbook's theme, loops through all worksheets and their shapes, and for each TextBox shape sets the font color to the retrieved theme color and adds a single underline, then saves the updated file.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook (create a new one if the input file does not exist)
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file '{inputPath}' not found. Creating a new workbook.");
                workbook = new Workbook();
            }

            // Retrieve the Hyperlink color from the workbook's theme
            Color hyperlinkColor = workbook.GetThemeColor(ThemeColorType.Hyperlink);
            Console.WriteLine($"Theme Hyperlink Color: {hyperlinkColor}");

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all shapes in the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    // Process only TextBox shapes
                    if (shape.AutoShapeType == AutoShapeType.TextBox)
                    {
                        // Apply the theme hyperlink color to the shape's text
                        shape.Font.Color = hyperlinkColor;

                        // Ensure the shape's text is underlined like a typical hyperlink
                        shape.Font.Underline = FontUnderlineType.Single;

                        Console.WriteLine($"Applied hyperlink color to shape '{shape.Name}' on sheet '{sheet.Name}'.");
                    }
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
