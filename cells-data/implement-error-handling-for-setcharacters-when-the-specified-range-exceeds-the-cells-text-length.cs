// Title: How to add error handling for Shape.Characters range overflow in Aspose.Cells C#
// Common Searches: C# Aspose.Cells shape.Characters throws ArgumentOutOfRangeException when length exceeds text | validate character start index and length before formatting shape text in Aspose.Cells | example of safe GetCharacters method for rectangle shape text in Aspose.Cells .NET
// Tags: shape characters range validation Aspose.Cells | argumentoutofrangeexception handling text formatting Aspose.Cells | c# getcharacters safe method Aspose.Cells | rectangle shape text formatting Aspose.Cells | aspocells error handling for setcharacters

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// Demonstrates creating a workbook with a rectangle shape, then safely retrieving a FontSetting for a specified character range using a custom GetCharactersSafe method that validates start index and length against the shape's text length, throws ArgumentOutOfRangeException for invalid ranges, applies formatting, and saves the workbook.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a rectangle shape with some text
        Shape shape = worksheet.Shapes.AddRectangle(1, 0, 0, 200, 100, 0);
        string initialText = "Hello Aspose.Cells!";
        shape.Text = initialText;

        // Define the character range we want to format
        int startIndex = 6;   // start after "Hello "
        int length = 20;      // intentionally longer than the remaining text

        try
        {
            // Attempt to get a FontSetting for the requested range with safety checks
            FontSetting fontSetting = GetCharactersSafe(shape, startIndex, length);

            // Apply some formatting if the range is valid
            fontSetting.Font.Color = Color.Red;
            fontSetting.Font.IsBold = true;
            fontSetting.Font.Size = 14;

            Console.WriteLine($"Formatting applied to characters {startIndex} through {startIndex + length - 1}.");
        }
        catch (ArgumentOutOfRangeException ex)
        {
            // Handle cases where the requested range is invalid
            Console.WriteLine($"Range error: {ex.Message}");
        }
        catch (Exception ex)
        {
            // Catch any other unexpected errors from Aspose.Cells
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }

        // Save the workbook to verify the result
        workbook.Save("SetCharactersErrorHandlingDemo.xlsx");
        Console.WriteLine("Workbook saved as SetCharactersErrorHandlingDemo.xlsx");
    }

    /// <param name="shape">The shape containing the text.</param>
    /// <param name="startIndex">Zero‑based start index of the character range.</param>
    /// <param name="length">Number of characters in the range.</param>
    /// <returns>FontSetting object for the specified character range.</returns>
    static FontSetting GetCharactersSafe(Shape shape, int startIndex, int length)
    {
        if (shape == null) throw new ArgumentNullException(nameof(shape));
        if (startIndex < 0) throw new ArgumentOutOfRangeException(nameof(startIndex), "Start index cannot be negative.");
        if (length < 0) throw new ArgumentOutOfRangeException(nameof(length), "Length cannot be negative.");

        // Retrieve the current text; treat null as empty string
        string text = shape.Text ?? string.Empty;

        // Validate start index against the text length
        if (startIndex > text.Length)
            throw new ArgumentOutOfRangeException(nameof(startIndex), $"Start index {startIndex} exceeds text length {text.Length}.");

        // Validate that the range does not exceed the text length
        if (startIndex + length > text.Length)
            throw new ArgumentOutOfRangeException(nameof(length), $"Requested range (start {startIndex}, length {length}) exceeds text length {text.Length}.");

        // The range is valid; call the Aspose.Cells API
        return shape.Characters(startIndex, length);
    }
}
