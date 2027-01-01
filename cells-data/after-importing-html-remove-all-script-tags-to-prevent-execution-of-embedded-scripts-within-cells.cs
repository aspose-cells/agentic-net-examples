using System;
using Aspose.Cells;
using System.Text.RegularExpressions;

class Program
{
    static void Main()
    {
        // Load the HTML file into an Aspose.Cells workbook
        Workbook workbook = new Workbook("input.html");

        // Loop through each worksheet in the workbook
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Loop through each cell in the worksheet
            foreach (Cell cell in sheet.Cells)
            {
                // Process only cells that contain string data (HTML)
                if (cell.Type == CellValueType.IsString)
                {
                    string htmlContent = cell.StringValue;

                    // Remove all <script>...</script> tags (case‑insensitive, multiline)
                    string cleanedContent = Regex.Replace(
                        htmlContent,
                        @"<script\b[^>]*>.*?</script>",
                        string.Empty,
                        RegexOptions.Singleline | RegexOptions.IgnoreCase);

                    // If any script tags were removed, update the cell value
                    if (cleanedContent != htmlContent)
                    {
                        cell.PutValue(cleanedContent);
                    }
                }
            }
        }

        // Save the workbook after cleaning the script tags
        workbook.Save("output.xlsx", SaveFormat.Xlsx);
    }
}