using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

class EmailHyperlinkProcessor
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Regular expression to detect email addresses
            Regex emailRegex = new Regex(@"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", RegexOptions.Compiled);

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the used range of the worksheet
                var usedRange = sheet.Cells.MaxDisplayRange; // Use var to avoid ambiguous 'Range' reference

                // Loop through each cell in the used range
                for (int row = usedRange.FirstRow; row <= usedRange.RowCount + usedRange.FirstRow - 1; row++)
                {
                    for (int col = usedRange.FirstColumn; col <= usedRange.ColumnCount + usedRange.FirstColumn - 1; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // Retrieve the cell's displayed text
                        string formattedText = cell.StringValue;

                        // Search for email addresses in the text
                        Match match = emailRegex.Match(formattedText);
                        if (match.Success)
                        {
                            string email = match.Value;

                            // Add a mailto hyperlink to the cell
                            sheet.Hyperlinks.Add(row, col, 1, 1, "mailto:" + email);

                            // Apply hyperlink style (blue & underlined)
                            Style hyperlinkStyle = workbook.CreateStyle();
                            hyperlinkStyle.Font.Color = Color.Blue;
                            hyperlinkStyle.Font.Underline = FontUnderlineType.Single;
                            cell.SetStyle(hyperlinkStyle);
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}