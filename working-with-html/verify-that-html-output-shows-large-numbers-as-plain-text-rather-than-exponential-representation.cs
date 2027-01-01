// Title: Export an Excel workbook to HTML with Aspose.Cells in C# while preserving large numbers as plain text
// Common Searches: how to export Excel to HTML using Aspose.Cells C# without scientific notation for big integers | Aspose.Cells C# keep large numeric values as text in HTML output | prevent exponential format when saving large numbers to HTML with Aspose.Cells | verify plain‑text rendering of 20‑digit numbers in Aspose.Cells generated HTML | store 12345678901234567890 as string in Excel cell to avoid scientific notation in HTML
// Tags: Aspose.Cells HTML export plain numeric string | prevent scientific notation in HTML output | HtmlSaveOptions preserve large integer as text | store large integer as string in Excel cell | verify plain text number in generated HTML

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, writes a 20‑digit number to cell A1 as a string and the same value to A2 as a double, saves the workbook to HTML using HtmlSaveOptions, and then reads the HTML file to confirm that the string‑based large number appears unchanged while no scientific‑notation representation is present.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and add a large number as a string.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Large numeric value that would normally be displayed in exponential form
            string largeNumberString = "12345678901234567890";

            // Store the value as a string to force plain‑text rendering
            cells["A1"].PutValue(largeNumberString);

            // Also store the same value as a numeric double (for comparison)
            // This will be rendered in exponential notation by default
            cells["A2"].PutValue(12345678901234567890d);

            // -----------------------------------------------------------------
            // 2. Save the workbook to HTML.
            // -----------------------------------------------------------------
            string htmlPath = "LargeNumberOutput.html";

            // HtmlSaveOptions can be used to control the output.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            // The ExportNumericString property is not available in recent versions;
            // storing the value as a string is sufficient to keep it as plain text.

            workbook.Save(htmlPath, htmlOptions);

            // -----------------------------------------------------------------
            // 3. Verify that the large number appears in the HTML as plain text.
            // -----------------------------------------------------------------
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine("ERROR: HTML file was not created.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlPath);

            bool containsPlainNumber = htmlContent.Contains(largeNumberString);
            bool containsExponential = htmlContent.Contains("1.23456789012346E+19") ||
                                       htmlContent.Contains("1.23457E+19") ||
                                       htmlContent.Contains("1.23456789E+19");

            Console.WriteLine("HTML file generated at: " + Path.GetFullPath(htmlPath));

            if (containsPlainNumber && !containsExponential)
            {
                Console.WriteLine("SUCCESS: Large number is rendered as plain text in the HTML output.");
            }
            else if (!containsPlainNumber)
            {
                Console.WriteLine("FAILURE: Large number string was not found in the HTML output.");
            }
            else
            {
                Console.WriteLine("WARNING: Large number may have been rendered in exponential form.");
                Console.WriteLine("Plain number found: " + containsPlainNumber);
                Console.WriteLine("Exponential representation found: " + containsExponential);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
