using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHtmlBrReplacement
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputHtmlPath = "input.html";
            string outputXlsxPath = "output.xlsx";

            // Verify input file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // Load the HTML file into a workbook.
                // LoadOptions with LoadFormat.Html ensures proper parsing of the HTML source.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Iterate through all worksheets and cells.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Use the cell enumerator to walk through every used cell.
                    foreach (Cell cell in cells)
                    {
                        // Process only string cells.
                        if (cell.Type == CellValueType.IsString)
                        {
                            string original = cell.StringValue;

                            // Quick check to avoid unnecessary regex work.
                            if (original.IndexOf("<br", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // Replace <br>, <br/>, <br /> (case‑insensitive) with a line feed.
                                string replaced = Regex.Replace(
                                    original,
                                    @"<br\s*/?>",
                                    "\n",
                                    RegexOptions.IgnoreCase);

                                // Update the cell only if a change occurred.
                                if (!original.Equals(replaced))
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
                workbook.Save(outputXlsxPath, SaveFormat.Xlsx);
                Console.WriteLine($"HTML imported and <br> tags replaced. Workbook saved to: {outputXlsxPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the HTML file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}