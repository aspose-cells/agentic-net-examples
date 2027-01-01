// Title: How to automatically apply the workbook theme's Hyperlink color to URL strings in Excel cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply theme hyperlink color to detected URLs in a worksheet | Add hyperlink objects and use the built‑in Hyperlink style when generating Excel files with Aspose.Cells | Detect URL strings in cells with regex and set hyperlink formatting via Aspose.Cells .NET | Programmatically format Excel cells as hyperlinks based on URL pattern using Aspose.Cells | Use Workbook.CreateBuiltinStyle to apply Hyperlink style from the workbook theme in C#
// Tags: apply theme hyperlink style Aspose.Cells | detect url strings in worksheet C# | add hyperlink objects programmatically Aspose.Cells | builtin hyperlink style workbook theme | regex based url detection Excel Aspose.Cells

using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example creates a workbook, inserts mixed text and URLs, uses a regular expression to find URL strings, adds real hyperlink objects to those cells, applies the workbook theme's built‑in Hyperlink style, and saves the file.
class Program
{
    static void Main()
    {
        // Path to the output Excel file
        const string outputPath = "HyperlinkThemeDemo.xlsx";

        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Insert sample data – some cells contain URLs, others contain plain text
            sheet.Cells["A1"].PutValue("https://www.google.com");
            sheet.Cells["A2"].PutValue("http://example.org");
            sheet.Cells["A3"].PutValue("Just some text");
            sheet.Cells["B1"].PutValue("www.microsoft.com");
            sheet.Cells["B2"].PutValue("ftp://ftp.example.com");
            sheet.Cells["B3"].PutValue("Another plain string");

            // Regular expression to detect URLs in cell text
            const string urlPattern = @"\b(?:https?://|ftp://|www\.)\S+\b";
            Regex urlRegex = new Regex(urlPattern, RegexOptions.IgnoreCase);

            // Retrieve the built‑in Hyperlink style from the workbook's theme
            Style hyperlinkStyle = workbook.CreateBuiltinStyle(BuiltinStyleType.Hyperlink);

            // Iterate through all used cells and apply the hyperlink style where a URL is found
            int maxRow = sheet.Cells.MaxDataRow;
            int maxCol = sheet.Cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];

                    // Process only string cells
                    if (cell.Type == CellValueType.IsString)
                    {
                        string cellText = cell.StringValue;

                        // If the cell text matches the URL pattern, treat it as a hyperlink
                        if (urlRegex.IsMatch(cellText))
                        {
                            // Add an actual hyperlink object – this also ensures Excel recognises it as a link
                            sheet.Hyperlinks.Add(row, col, 1, 1, cellText);

                            // Apply the theme's hyperlink style to the cell
                            cell.SetStyle(hyperlinkStyle);
                        }
                    }
                }
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
