using System;
using Aspose.Cells;

namespace SetDefaultPercentageFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a new style for percentage with two decimal places
                Style percentStyle = workbook.CreateStyle();
                // Built‑in format ID 10 corresponds to "0.00%"
                percentStyle.Number = 10;

                // Set the workbook's default style so all new cells inherit the percentage format
                workbook.DefaultStyle = percentStyle;

                // Demonstrate the default format by adding a few values
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue(0.1234); // Displays as 12.34%
                cells["A2"].PutValue(0.5);    // Displays as 50.00%
                cells["A3"].PutValue(0.9876); // Displays as 98.76%

                // Save the workbook to verify the result
                string outputPath = "DefaultPercentageFormat.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cells A1:A3 should display percentages with two decimal places.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}