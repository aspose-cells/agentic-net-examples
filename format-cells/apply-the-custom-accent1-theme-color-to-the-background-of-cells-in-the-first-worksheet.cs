using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for input and output files.
        // If the input file does not exist, a new workbook will be created.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Sample data to demonstrate the theme color effect.
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Price");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(2.5);
                ws.Cells["A3"].PutValue("Orange");
                ws.Cells["B3"].PutValue(1.8);
                ws.Cells["A4"].PutValue("Total:");
                ws.Cells["B4"].Formula = "=SUM(B2:B3)";

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // Access the first worksheet.
            Worksheet firstSheet = workbook.Worksheets[0];
            Cells cells = firstSheet.Cells;

            // Create a style that uses the Accent1 theme color as the background.
            Style accentStyle = workbook.CreateStyle();
            accentStyle.Pattern = BackgroundType.Solid;
            accentStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0); // No tint adjustment.

            // Define the range to which the style will be applied.
            // Here we apply it to A1:B10 for demonstration purposes.
            Aspose.Cells.Range targetRange = cells.CreateRange("A1:B10");

            // Apply the style only to the cell shading (background) part.
            StyleFlag flag = new StyleFlag();
            flag.CellShading = true; // Apply background only.

            targetRange.ApplyStyle(accentStyle, flag);

            // Save the workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}