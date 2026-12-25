using System;
using Aspose.Cells;

namespace SetPageMargins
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

                // Set custom page margins (in inches)
                worksheet.PageSetup.TopMargin = 0.5;
                worksheet.PageSetup.BottomMargin = 0.5;
                worksheet.PageSetup.LeftMargin = 0.3;
                worksheet.PageSetup.RightMargin = 0.3;

                // Add some sample data to illustrate the margins
                worksheet.Cells["A1"].PutValue("Custom Page Margins Applied:");
                worksheet.Cells["A2"].PutValue("Top Margin: 0.5 inches");
                worksheet.Cells["A3"].PutValue("Bottom Margin: 0.5 inches");
                worksheet.Cells["A4"].PutValue("Left Margin: 0.3 inches");
                worksheet.Cells["A5"].PutValue("Right Margin: 0.3 inches");

                // Save the workbook
                string outputFile = "CustomMargins.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while setting page margins:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}