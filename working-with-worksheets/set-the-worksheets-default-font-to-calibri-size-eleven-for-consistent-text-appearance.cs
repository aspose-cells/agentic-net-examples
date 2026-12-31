using System;
using System.IO;
using Aspose.Cells;

namespace SetDefaultFontDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for input and output workbooks
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the default font for the entire workbook (affects new cells)
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.Name = "Calibri";
                defaultStyle.Font.Size = 11;
                workbook.DefaultStyle = defaultStyle; // apply changes

                // Create a style flag to apply only font properties to existing cells
                StyleFlag flag = new StyleFlag
                {
                    FontName = true,
                    FontSize = true
                };

                // Apply the style to the used range of the worksheet
                Aspose.Cells.Range usedRange = worksheet.Cells.MaxDisplayRange;
                usedRange.ApplyStyle(defaultStyle, flag);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with default font set to Calibri 11 at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while setting the default font:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}