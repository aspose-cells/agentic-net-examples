using System;
using Aspose.Cells;

namespace ZoomDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the zoom level to 150%
                worksheet.Zoom = 150;

                // Output the current zoom setting
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" zoom set to {worksheet.Zoom}%.");

                // Save the workbook to a file
                string outputFile = "ZoomDemo.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}