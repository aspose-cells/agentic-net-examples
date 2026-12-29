using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ReplacePlaceholdersInTextBox
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file (adjust as needed)
            const string outputPath = "PlaceholderReplacedTextBox.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Add a TextBox to the worksheet
                // Parameters: topRow, top, leftColumn, left, height, width
                int textboxIndex = sheet.TextBoxes.Add(2, 2, 200, 300);
                TextBox textBox = sheet.TextBoxes[textboxIndex];

                // 3. Set initial text containing placeholders
                textBox.Text = "Dear <TAG_A>,\nYour order <TAG_B> has been shipped.\nThank you, <TAG_C> Team.";

                // 4. Define the placeholder-to-value mapping
                Dictionary<string, string> placeholderMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "<TAG_A>", "Customer" },
                    { "<TAG_B>", "#12345" },
                    { "<TAG_C>", "Acme Corp" }
                };

                // 5. Replace each placeholder in the TextBox text
                string updatedText = textBox.Text;
                foreach (KeyValuePair<string, string> kvp in placeholderMap)
                {
                    if (!string.IsNullOrEmpty(kvp.Key))
                    {
                        updatedText = updatedText.Replace(kvp.Key, kvp.Value);
                    }
                }

                // 6. Assign the replaced text back to the TextBox
                textBox.Text = updatedText;

                // Optional: Adjust textbox appearance
                textBox.Font.Size = 12;
                textBox.Font.Color = System.Drawing.Color.DarkBlue;
                textBox.Placement = PlacementType.FreeFloating;

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}