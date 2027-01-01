using System;
using Aspose.Cells;

namespace SetLeftMarginAndExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Optionally put some data to demonstrate the margin effect
                worksheet.Cells["A1"].PutValue("Demo: Left margin set to 0.5 inches");
                worksheet.Cells["A2"].PutValue("The content should start half an inch from the left edge when printed.");

                // Set the left margin to 0.5 inches.
                // PageSetup margins are measured in inches.
                worksheet.PageSetup.LeftMargin = 0.5;

                // Define the output file path
                string outputPath = "LeftMarginDemo.xls";

                // Save the workbook in Excel 97‑2003 format (XLS)
                workbook.Save(outputPath, SaveFormat.Excel97To2003);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}' with left margin set to 0.5 inches.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}