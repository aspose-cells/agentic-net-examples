// Title: Replace <DATE> placeholders in all Excel TextBox shapes with the current yyyy‑MM‑dd date using Aspose.Cells for .NET
// Common Searches: how to replace <DATE> placeholder in every TextBox of an Excel file using Aspose.Cells C# | Aspose.Cells C# iterate through worksheets and update TextBox text with current date | batch replace text in Excel TextBox shapes with formatted date using Aspose.Cells | C# program to substitute <DATE> tag in Excel TextBoxes with today's date | Aspose.Cells replace placeholder in TextBox collection across all sheets
// Tags: Aspose.Cells batch TextBox content update | replace date placeholder in Excel shape text | iterate worksheets to modify TextBox collection | insert system date yyyy-MM-dd into Excel shapes | C# Excel TextBox placeholder replacement

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// Loads an Excel workbook, iterates over every worksheet and each TextBox shape, replaces any <DATE> placeholder with the system's current date formatted as yyyy-MM-dd, counts the replacements, and saves the updated workbook.
class Program
{
    static void Main(string[] args)
    {
        // Expect at least the input file path.
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        string today = DateTime.Now.ToString("yyyy-MM-dd");
        int replaceCount = 0;

        // Iterate through all worksheets.
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            TextBoxCollection textBoxes = sheet.TextBoxes;

            // Iterate through each TextBox in the worksheet.
            for (int i = 0; i < textBoxes.Count; i++)
            {
                TextBox tb = textBoxes[i];

                // Skip empty TextBoxes.
                if (string.IsNullOrEmpty(tb.Text))
                    continue;

                // Replace all occurrences of <DATE>.
                if (tb.Text.Contains("<DATE>"))
                {
                    string newText = tb.Text.Replace("<DATE>", today);
                    tb.Text = newText;
                    replaceCount++;
                    Console.WriteLine($"Replaced <DATE> in TextBox {i} on sheet \"{sheet.Name}\".");
                }
            }
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\". Total replacements made: {replaceCount}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook to \"{outputPath}\": {ex.Message}");
        }
    }
}
