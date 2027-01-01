// Title: Set a custom RGB background color for Excel header cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set header row fill color using RGB values | how to apply solid background color to first row in an Excel file with Aspose.Cells | C# change header cell background to a custom color in .xlsx using Aspose.Cells | apply custom fill color to Excel header cells programmatically with Aspose.Cells .NET | set header style foreground color with System.Drawing in an Aspose.Cells workbook
// Tags: header row fill color Aspose.Cells | custom RGB background Aspose.Cells .NET | solid background pattern Excel workbook | apply style to first row cells C# | foreground color using System.Drawing in Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ApplyHeaderFillColor
{
    // The example loads an existing workbook or creates a new one, defines a solid fill style with a custom RGB color (CornflowerBlue), makes the header text bold and white, applies the style to every cell in the first row, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Sample header row
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["C1"].PutValue("Price");

                    // Sample data rows
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["C2"].PutValue(0.5);

                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(20);
                    ws.Cells["C3"].PutValue(0.3);
                }

                // Get the first worksheet (you can modify this to target a specific sheet)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the last used column in the header row (row index 0)
                int lastColumn = cells.MaxColumn;

                // Create a style for the header cells
                Style headerStyle = workbook.CreateStyle();

                // Set a solid fill pattern
                headerStyle.Pattern = BackgroundType.Solid;

                // Define a custom RGB fill color (example: RGB(100, 149, 237) – CornflowerBlue)
                Color customFillColor = Color.FromArgb(100, 149, 237);
                headerStyle.ForegroundColor = customFillColor;

                // Optional: make the header text bold and white for contrast
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Color = Color.White;

                // Apply the style to each cell in the header row
                for (int col = 0; col <= lastColumn; col++)
                {
                    Cell headerCell = cells[0, col];
                    headerCell.SetStyle(headerStyle);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
