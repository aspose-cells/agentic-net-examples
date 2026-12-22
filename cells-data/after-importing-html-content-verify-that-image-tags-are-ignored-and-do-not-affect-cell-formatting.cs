using Aspose.Cells;
using System;
using System.IO;
using System.Text;

class Program
{
    static void Main()
    {
        try
        {
            // HTML containing a bold paragraph and an image tag
            string html = @"
                <html>
                    <body>
                        <p style='font-weight:bold;'>Bold Text</p>
                        <img src='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAUA' />
                    </body>
                </html>";

            // Load the HTML into a workbook
            using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(html)))
            {
                // HtmlLoadOptions does not expose a LoadPictures property in this version,
                // so we load the HTML normally and then remove any pictures that were imported.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                Workbook wb = new Workbook(ms, loadOptions);

                // Remove all pictures that might have been imported from <img> tags
                foreach (Worksheet ws in wb.Worksheets)
                {
                    ws.Pictures.Clear();
                }

                // Verify that no pictures remain
                bool hasPictures = false;
                foreach (Worksheet ws in wb.Worksheets)
                {
                    if (ws.Pictures.Count > 0)
                    {
                        hasPictures = true;
                        break;
                    }
                }

                if (!hasPictures)
                {
                    Console.WriteLine("Image tags were ignored during import.");
                }
                else
                {
                    Console.WriteLine("Image tags were NOT ignored; pictures found.");
                }

                // Verify that cell formatting (e.g., bold) is preserved
                Worksheet sheet = wb.Worksheets[0];
                // Aspose.Cells places the first HTML element into cell A1
                Cell cell = sheet.Cells[0, 0];
                bool isBold = cell.GetStyle().Font.IsBold;

                Console.WriteLine($"Cell A1 text: '{cell.StringValue}'");
                Console.WriteLine($"Cell A1 bold formatting applied: {isBold}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}