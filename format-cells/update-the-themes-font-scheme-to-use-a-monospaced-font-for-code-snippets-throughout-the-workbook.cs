// Title: How to set a monospaced font (e.g., Consolas) for the entire workbook theme using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change workbook default font to Consolas for code snippets | set global monospaced font in an Excel file with Aspose.Cells .NET | apply a custom font scheme to all cells in a workbook using Aspose.Cells API | update Excel theme font to a monospaced type programmatically in C# | use Aspose.Cells to modify default style font across worksheets
// Tags: Aspose.Cells default style monospaced font | C# workbook theme font update Aspose.Cells | global font style Excel Aspose.Cells | apply Consolas font to entire workbook | modify workbook default style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateThemeFontScheme
{
    // The example loads an existing workbook (or creates a new one), changes the workbook's default style to use a monospaced font such as Consolas, optionally demonstrates the change on a sample cell, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load existing workbook or create a new one.
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Input file not found. Created a new workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Define the monospaced font to be used for code snippets.
            string monoFont = "Consolas";

            // Update the default style of the workbook to use the monospaced font.
            try
            {
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.Name = monoFont;
                // Apply the modified default style back to the workbook.
                workbook.DefaultStyle = defaultStyle;
                Console.WriteLine($"Default workbook font set to \"{monoFont}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error updating default style: {ex.Message}");
            }

            // OPTIONAL: Demonstrate that the font change is applied by adding a sample cell.
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cell sampleCell = sheet.Cells["A1"];
                sampleCell.PutValue("Code snippet example: Console.WriteLine(\"Hello World\");");

                // Create a style that explicitly uses the monospaced font.
                Style style = workbook.CreateStyle();
                style.Font.Name = monoFont;
                sampleCell.SetStyle(style);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error adding sample cell: {ex.Message}");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
