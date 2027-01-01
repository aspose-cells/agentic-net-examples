using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a textbox to the worksheet (row, column, width, height)
            int textboxIndex = worksheet.TextBoxes.Add(2, 2, 300, 100);
            TextBox textbox = worksheet.TextBoxes[textboxIndex];

            // Set the full text of the textbox
            textbox.Text = "Important: Review the quarterly report and finalize the budget.";

            // Highlight specific words by increasing their font size
            HighlightWord(textbox, "Review", 16);
            HighlightWord(textbox, "finalize", 16);

            // Save the workbook
            string outputPath = "PartialFontSizeTextbox.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    /// <summary>
    /// Increases the font size of the first occurrence of a word inside a TextBox.
    /// </summary>
    /// <param name="textbox">The TextBox object.</param>
    /// <param name="word">The word to highlight.</param>
    /// <param name="newFontSize">The desired font size (integer).</param>
    static void HighlightWord(TextBox textbox, string word, int newFontSize)
    {
        if (textbox == null || string.IsNullOrEmpty(word))
            return;

        try
        {
            // Find the start index of the word in the textbox text
            int startIndex = textbox.Text.IndexOf(word, StringComparison.Ordinal);
            if (startIndex < 0)
            {
                Console.WriteLine($"Word \"{word}\" not found in the textbox text.");
                return;
            }

            // Retrieve the FontSetting for the specified range and modify its size
            FontSetting fontSetting = textbox.Characters(startIndex, word.Length);
            if (fontSetting != null && fontSetting.Font != null)
            {
                // Font.Size expects an integer in this context; assign directly
                fontSetting.Font.Size = newFontSize;
            }
            else
            {
                Console.WriteLine($"Unable to retrieve FontSetting for word \"{word}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while highlighting word \"{word}\": {ex.Message}");
        }
    }
}