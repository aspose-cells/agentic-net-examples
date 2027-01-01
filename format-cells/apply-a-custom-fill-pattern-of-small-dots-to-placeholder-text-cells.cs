// Title: Apply a Gray25 dotted fill pattern to Excel cells containing placeholder text using Aspose.Cells for .NET
// Common Searches: how to set a Gray25 dotted background for cells with placeholders in Aspose.Cells C# | Aspose.Cells style cells that contain curly braces with a small dot pattern | C# code to apply a custom dot fill to placeholder cells in an existing workbook | using Aspose.Cells to highlight template variables with a dot pattern | apply Gray25 pattern to specific cells based on their text content in .NET
// Tags: apply dot fill pattern Aspose.Cells | Gray25 background type Aspose.Cells | style cells containing placeholders .NET | set foreground and background colors Aspose.Cells style | highlight template variables with dot pattern Excel

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The example loads an existing workbook or creates a new one with placeholder cells, iterates through all cells to find text that includes curly braces, creates a style using the Gray25 pattern (small dots) with black foreground and white background colors, applies this style to each matching cell, and saves the updated workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks.
        string inputPath = "Input.xlsx";
        string outputPath = "Output_WithDotPattern.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a new one with sample placeholders.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                ws.Cells["A1"].PutValue("{Name}");
                ws.Cells["B2"].PutValue("{Date}");
                ws.Cells["C3"].PutValue("{Address}");
                ws.Cells["D4"].PutValue("Regular text");

                Console.WriteLine("Created a new workbook with sample placeholder cells.");
            }

            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Apply a dotted fill pattern to cells containing placeholder text.
            foreach (Cell cell in cells)
            {
                string cellText = cell.StringValue;
                if (!string.IsNullOrEmpty(cellText) && cellText.Contains("{") && cellText.Contains("}"))
                {
                    Style dotStyle = workbook.CreateStyle();

                    // Use Gray25 pattern which renders as small dots.
                    dotStyle.Pattern = BackgroundType.Gray25;
                    dotStyle.ForegroundColor = Color.Black;   // Dot color
                    dotStyle.BackgroundColor = Color.White;   // Background color

                    cell.SetStyle(dotStyle);
                    Console.WriteLine($"Applied dot pattern to cell {cell.Name} containing placeholder \"{cellText}\".");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
