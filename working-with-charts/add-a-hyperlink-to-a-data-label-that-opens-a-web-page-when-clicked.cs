using System;
using System.Drawing;
using Aspose.Cells;

namespace AddHyperlinkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Define the cell that will contain the hyperlink text.
                Cell targetCell = sheet.Cells["A1"];
                targetCell.PutValue("Visit Aspose");

                // Add a hyperlink to the cell (range of 1 row x 1 column).
                int row = targetCell.Row;
                int column = targetCell.Column;
                // Correct parameter order: row, column, totalRows, totalColumns, hyperlink address.
                sheet.Hyperlinks.Add(row, column, 1, 1, "https://www.aspose.com");

                // Apply typical hyperlink style (blue and underlined).
                Style hyperlinkStyle = workbook.CreateStyle();
                hyperlinkStyle.Font.Color = Color.Blue;
                hyperlinkStyle.Font.Underline = FontUnderlineType.Single;
                targetCell.SetStyle(hyperlinkStyle);

                // Save the workbook to a file.
                string outputPath = "HyperlinkDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file and click on cell A1 to navigate to the web page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}