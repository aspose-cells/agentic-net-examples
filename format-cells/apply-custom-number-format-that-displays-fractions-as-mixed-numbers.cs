// Title: How to apply a custom mixed-number format (# ?/?) to cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# format cell as mixed number fraction | set custom number format '# ?/?' in Aspose.Cells workbook | display decimal values as mixed numbers in Excel with Aspose.Cells .NET | apply mixed number style to a column using Aspose.Cells API | C# Aspose.Cells example for fraction mixed number formatting
// Tags: custom mixed number format Aspose.Cells | fraction mixed number style .NET | apply # ?/? number format Excel | cell style custom format C# | save workbook with mixed number format

using System;
using Aspose.Cells;

namespace MixedNumberFormatDemo
{
    // The example creates a workbook, writes decimal values to column A, defines a style with the custom number format "# ?/?" to show values as mixed numbers (e.g., 2 3/4), applies the style to each cell, and saves the file as MixedNumberFormat.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Prepare some sample decimal values that will be displayed as mixed numbers
                double[] values = { 1.5, 2.75, 3.125, 4.33333, 5.0 };

                // Apply the custom mixed number format "# ?/?" to each cell in column A
                for (int i = 0; i < values.Length; i++)
                {
                    // Put the numeric value into the cell (A1, A2, ...)
                    Cell cell = worksheet.Cells[i, 0]; // column 0 = "A"
                    cell.PutValue(values[i]);

                    // Create a style with the custom mixed number format
                    Style mixedNumberStyle = workbook.CreateStyle();
                    mixedNumberStyle.Custom = "# ?/?"; // Displays as mixed number (e.g., 2 3/4)

                    // Apply the style to the cell
                    cell.SetStyle(mixedNumberStyle);
                }

                // Save the workbook to a file
                string outputPath = "MixedNumberFormat.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The cells in column A now display fractions as mixed numbers.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console; no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
