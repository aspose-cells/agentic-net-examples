using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Drawing;
using Aspose.Cells;

class Program
{
    // Regular expression pattern for email addresses
    private static readonly Regex EmailRegex = new Regex(
        @"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}",
        RegexOptions.Compiled);

    static void Main(string[] args)
    {
        try
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "Input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "Output.xlsx";

            Workbook workbook;

            // Load existing workbook or create a sample one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Emails";

                // Sample cells containing email addresses and other text
                sheet.Cells["A1"].PutValue("Contact: john.doe@example.com");
                sheet.Cells["A2"].PutValue("No email here");
                sheet.Cells["B1"].PutValue("Support: support@mydomain.org");
                sheet.Cells["C3"].PutValue("Multiple: first@one.com; second@two.net");

                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook with sample data.");
            }

            // Process each worksheet
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                try
                {
                    int maxRow = worksheet.Cells.MaxDataRow;
                    int maxCol = worksheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = worksheet.Cells[row, col];
                            if (cell == null) continue;

                            // Get the cell's displayed text
                            string cellText = cell.StringValue ?? string.Empty;

                            // Find email addresses
                            MatchCollection matches = EmailRegex.Matches(cellText);
                            if (matches.Count == 0) continue;

                            // Add a mailto hyperlink for each email found
                            foreach (Match match in matches)
                            {
                                string email = match.Value;
                                string mailto = $"mailto:{email}";
                                worksheet.Hyperlinks.Add(row, col, 1, 1, mailto);
                            }

                            // Style the cell to look like a hyperlink (blue & underlined)
                            Style style = cell.GetStyle();
                            style.Font.Color = Color.Blue;
                            style.Font.Underline = FontUnderlineType.Single;
                            cell.SetStyle(style);
                        }
                    }
                }
                catch (Exception wsEx)
                {
                    Console.Error.WriteLine($"Error processing worksheet \"{worksheet.Name}\": {wsEx.Message}");
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}