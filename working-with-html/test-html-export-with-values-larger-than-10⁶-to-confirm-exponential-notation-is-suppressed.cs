// Title: Export numbers greater than 1 million to HTML without scientific notation using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export large numbers to HTML without scientific notation | prevent exponential notation in HTML output when saving workbook with Aspose.Cells | verify that exported HTML from Aspose.Cells does not contain E+ format for big values | store numeric values as strings to keep full digits in Aspose.Cells HTML export | C# check generated HTML file for scientific notation after using HtmlSaveOptions
// Tags: Aspose.Cells HTML export large numbers | suppress scientific notation Aspose.Cells | HtmlSaveOptions numeric formatting | C# write numbers as strings for HTML conversion | validate HTML output for exponential notation

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, writes several values larger than one million as string literals to preserve full digits, saves the worksheet as an HTML file using HtmlSaveOptions, and then reads the generated HTML to confirm that no scientific (E+) notation appears.
class Program
{
    static void Main()
    {
        // Path for the generated HTML file
        string htmlPath = "LargeNumbersExport.html";

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate cells with values larger than 10^6 as strings to avoid scientific notation
        double[] largeValues = new double[]
        {
            1_000_001,          // just above 1 million
            12_345_678,         // 12 million
            123_456_789_012,    // 123 billion
            9_999_999_999_999   // near 10 trillion
        };

        for (int i = 0; i < largeValues.Length; i++)
        {
            // Store the value as a string so the HTML export keeps the exact digits
            cells[i, 0].PutValue(largeValues[i].ToString());
        }

        // Configure HTML save options (no special numeric settings needed)
        HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

        // Save the workbook as HTML
        try
        {
            workbook.Save(htmlPath, htmlOptions);
            Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during HTML export: {ex.Message}");
            return;
        }

        // Verify that the HTML does not contain exponential notation (e.g., "E+")
        try
        {
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine("Generated HTML file not found.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlPath);
            bool containsExponential = htmlContent.IndexOf("E+", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                       htmlContent.IndexOf("e+", StringComparison.OrdinalIgnoreCase) >= 0;

            if (containsExponential)
            {
                Console.WriteLine("FAILURE: Exponential notation was found in the exported HTML.");
            }
            else
            {
                Console.WriteLine("SUCCESS: No exponential notation detected. Large numbers are displayed as plain digits.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading the generated HTML file: {ex.Message}");
        }
    }
}
