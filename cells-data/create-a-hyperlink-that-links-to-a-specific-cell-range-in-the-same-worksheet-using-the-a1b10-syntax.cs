using System;
using System.Drawing;
using Aspose.Cells;

namespace HyperlinkToRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Populate some data in the range A1:B10 that we will link to
                for (int row = 0; row < 10; row++)
                {
                    // Column A (index 0) – label
                    worksheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    // Column B (index 1) – numeric value
                    worksheet.Cells[row, 1].PutValue((row + 1) * 10);
                }

                // Add a hyperlink in cell C1 (row 0, column 2) that points to the range A1:B10
                // The '#A1:B10' syntax creates an internal link to the same worksheet.
                worksheet.Hyperlinks.Add(0, 2, 1, 1, "#A1:B10");

                // Optionally, put some visible text in the hyperlink cell
                worksheet.Cells[0, 2].PutValue("Go to A1:B10");

                // Apply a basic style so the user can see it's a hyperlink
                Style linkStyle = workbook.CreateStyle();
                linkStyle.Font.Color = Color.Blue;
                linkStyle.Font.Underline = FontUnderlineType.Single;
                worksheet.Cells[0, 2].SetStyle(linkStyle);

                // Save the workbook to a file
                string outputPath = "HyperlinkToRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");

                // Verify the hyperlink was added
                Hyperlink addedLink = worksheet.Hyperlinks[0];
                Console.WriteLine($"Hyperlink address: {addedLink.Address}");
                Console.WriteLine($"Hyperlink type: {addedLink.LinkType}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}