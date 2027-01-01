using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace OtsToOdsConverter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input template and output file.
            // Adjust these paths as needed for your environment.
            string templatePath = "template.ots";
            string outputPath = "result.ods";

            // Define placeholder replacements.
            // Keys are the exact placeholder strings that appear in the template.
            var replacements = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "${CompanyName}", "Acme Corp" },
                { "${ReportDate}", DateTime.Today.ToString("yyyy-MM-dd") },
                { "${PreparedBy}", "John Doe" }
                // Add more placeholder/value pairs as required.
            };

            try
            {
                // Load the OTS template.
                // The SaveFormat for OTS is automatically detected by the file extension.
                Workbook workbook = new Workbook(templatePath);

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the used range of the worksheet to limit the iteration.
                    var cells = sheet.Cells;
                    var maxRow = cells.MaxDataRow;
                    var maxColumn = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell.Type == CellValueType.IsString && cell.Value != null)
                            {
                                string cellText = cell.StringValue;
                                bool replaced = false;

                                foreach (var kvp in replacements)
                                {
                                    if (cellText.Contains(kvp.Key))
                                    {
                                        cellText = cellText.Replace(kvp.Key, kvp.Value);
                                        replaced = true;
                                    }
                                }

                                if (replaced)
                                {
                                    cell.PutValue(cellText);
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook as an ODS file.
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Template processed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the template:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}