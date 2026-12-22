using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsHyperlinkExample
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
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell where the hyperlink will be placed.
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue("Open Network Share");

                // UNC path to the network share.
                string uncPath = @"\\ServerName\Share\Folder\File.txt";

                // Add the hyperlink to the cell (single cell range: 1 row, 1 column).
                worksheet.Hyperlinks.Add(targetCell.Row, targetCell.Column, 1, 1, uncPath);

                // Apply a typical hyperlink style (blue and underlined).
                Style hyperlinkStyle = workbook.CreateStyle();
                hyperlinkStyle.Font.Color = Color.Blue;
                hyperlinkStyle.Font.Underline = FontUnderlineType.Single;
                targetCell.SetStyle(hyperlinkStyle);

                // Save the workbook to a file.
                workbook.Save("NetworkShareHyperlink.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}