// Title: How to verify that Aspose.Cells .NET saves hyperlinks with target="_blank" in generated HTML
// Common Searches: Aspose.Cells C# check hyperlink target attribute after HTML export | validate target=_blank in HTML output from Aspose.Cells workbook | C# code to ensure Excel hyperlinks open in new tab when saved as HTML with Aspose.Cells | how to test Aspose.Cells HtmlSaveOptions renders links with _blank target | unit test for Aspose.Cells HTML export hyperlink target attribute
// Tags: Aspose.Cells HtmlSaveOptions hyperlink target verification | C# Aspose.Cells export Excel to HTML with link target blank | validate generated HTML anchor target attribute using Aspose.Cells | hyperlink rendering in Aspose.Cells HTML export | Aspose.Cells .NET HTML export link target attribute

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example creates a workbook, adds a hyperlink to cell A1, saves the workbook to an in‑memory HTML stream with HtmlSaveOptions, reads the HTML string, and checks whether the anchor tag includes the attribute target="_blank", outputting the validation result to the console.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Add a hyperlink to cell A1 (the hyperlink points to an external URL)
            sheet.Hyperlinks.Add("A1", 1, 1, "https://www.example.com");

            // 3. Configure HTML save options (default behavior renders hyperlinks with target="_blank")
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

            // 4. Save the workbook to a memory stream as HTML
            using (MemoryStream htmlStream = new MemoryStream())
            {
                workbook.Save(htmlStream, htmlOptions);
                htmlStream.Position = 0; // rewind the stream for reading

                // 5. Read the generated HTML into a string
                string htmlContent;
                using (StreamReader reader = new StreamReader(htmlStream, Encoding.UTF8))
                {
                    htmlContent = reader.ReadToEnd();
                }

                // 6. Verify that the hyperlink contains target="_blank"
                bool containsBlankTarget = htmlContent.Contains("target=\"_blank\"");

                // 7. Output the validation result
                Console.WriteLine("Generated HTML contains target=\"_blank\": " + containsBlankTarget);
                if (!containsBlankTarget)
                {
                    Console.WriteLine("Validation failed. HTML snippet:");
                    int index = htmlContent.IndexOf("<a", StringComparison.OrdinalIgnoreCase);
                    if (index >= 0)
                    {
                        int end = htmlContent.IndexOf('>', index);
                        if (end > index)
                        {
                            Console.WriteLine(htmlContent.Substring(index, Math.Min(200, end - index + 1)));
                        }
                    }
                }
                else
                {
                    Console.WriteLine("Validation succeeded. Hyperlink correctly rendered with target=\"_blank\".");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
