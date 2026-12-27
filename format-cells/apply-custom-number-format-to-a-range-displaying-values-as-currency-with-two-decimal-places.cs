using System;
using Aspose.Cells;

namespace CustomNumberFormatDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample numeric data in column B.
                worksheet.Cells["B2"].PutValue(1234.5);
                worksheet.Cells["B3"].PutValue(5678.9);
                worksheet.Cells["B4"].PutValue(0);
                worksheet.Cells["B5"].PutValue(-2500.75);

                // Create a custom style for currency with two decimal places.
                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Custom = "$#,##0.00";

                // Define which style attributes should be applied.
                StyleFlag styleFlag = new StyleFlag();
                styleFlag.NumberFormat = true; // Apply the number format.

                // Apply the custom style to the desired range (B2:B5).
                Aspose.Cells.Range range = worksheet.Cells.CreateRange("B2:B5");
                range.ApplyStyle(currencyStyle, styleFlag);

                // Save the workbook to a file.
                string outputPath = "CustomNumberFormat.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}