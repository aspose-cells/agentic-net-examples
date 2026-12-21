// Title: C# – Replace HTML <br> tags with line feed characters in worksheet cells after importing HTML into an Aspose.Cells workbook
// Common Searches: how to convert <br> tags to newline characters in Aspose.Cells after loading an HTML file | C# replace HTML line break tags in Excel cells using Aspose.Cells | remove <br> elements from imported HTML content in Aspose.Cells worksheets | Aspose.Cells replace <br/> with \n in string cells after HTML import | auto‑fit rows after inserting line feeds in Aspose.Cells C#
// Tags: br tag replacement in Aspose.Cells worksheets | HTML to Excel line feed conversion using Aspose.Cells | auto‑fit rows after newline insertion Aspose.Cells | load HTML workbook with LoadFormat.Html Aspose | string cell regex processing Aspose.Cells C#

using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlImportReplaceBr
{
    // The example loads an HTML file into an Aspose.Cells Workbook using LoadFormat.Html, scans all used string cells, and uses a case‑insensitive regular expression to replace <br>, <br/>, and <br /> tags with a newline character. Updated values are written back to the cells, rows are auto‑fitted for proper display, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input HTML and output workbook
            const string inputHtmlPath = "input.html";
            const string outputExcelPath = "output.xlsx";

            try
            {
                // Load the HTML file into a workbook.
                // LoadOptions with LoadFormat.Html tells Aspose.Cells to treat the source as HTML.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Regular expression that matches <br>, <br/>, <br />, case‑insensitively.
                Regex brRegex = new Regex(@"<br\s*/?>", RegexOptions.IgnoreCase);

                // Iterate through all worksheets and cells.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Loop through used range to avoid scanning empty cells.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Process only string cells that may contain HTML.
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;
                                if (string.IsNullOrEmpty(original))
                                    continue;

                                // Replace any <br> tags with a line feed character.
                                string replaced = brRegex.Replace(original, "\n");

                                // If a replacement occurred, write the new value back.
                                if (!ReferenceEquals(original, replaced))
                                {
                                    cell.PutValue(replaced);
                                }
                            }
                        }
                    }

                    // Optional: autofit rows so the new line feeds are displayed correctly.
                    sheet.AutoFitRows();
                }

                // Save the modified workbook.
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"HTML imported and <br> tags replaced. Output saved to '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
