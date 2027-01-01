using System;
using System.IO;
using System.Text;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Sample HTML containing a line break tag (<br>)
            string html = @"
                <html>
                    <body>
                        <table>
                            <tr>
                                <td>First line<br>Second line</td>
                            </tr>
                        </table>
                    </body>
                </html>";

            // Load HTML into a workbook using a memory stream
            byte[] htmlBytes = Encoding.UTF8.GetBytes(html);
            using (MemoryStream stream = new MemoryStream(htmlBytes))
            {
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(stream, loadOptions);

                // Access the first worksheet and the cell that should contain the imported text
                Worksheet sheet = workbook.Worksheets[0];
                Cell targetCell = sheet.Cells["A1"]; // A1 is the default location for the first cell

                // Retrieve the cell's string value
                string cellText = targetCell.StringValue;

                // Verify that the <br> tag was rendered as an actual new line character
                bool containsLineBreak = cellText.Contains("\n");

                // Output the verification result
                Console.WriteLine("Cell Text:");
                Console.WriteLine(cellText);
                Console.WriteLine();
                Console.WriteLine("Contains line break: " + containsLineBreak);

                // Save the workbook to verify the result visually if needed
                string outputPath = "ImportedHtml.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}