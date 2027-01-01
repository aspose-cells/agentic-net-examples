using System;
using System.Drawing;
using Aspose.Cells;

namespace SetWorksheetTabColor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the tab color to blue
                worksheet.TabColor = Color.Blue;

                // Optional: display confirmation in console
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" tab color set to: {worksheet.TabColor}");

                // Define output file path
                string outputPath = "WorksheetWithBlueTab.xlsx";

                // Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while setting the worksheet tab color:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}