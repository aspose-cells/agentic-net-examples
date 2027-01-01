// Title: Validate that all Aspose.Cells smart marker placeholders are replaced after processing a workbook with WorkbookDesigner in C#
// Common Searches: C# check for unreplaced smart markers after Aspose.Cells WorkbookDesigner.Process | how to scan Excel cells for &= placeholders using Aspose.Cells in .NET | verify smart marker replacement in a generated Excel file with Aspose.Cells C# | detect remaining smart markers in a processed workbook using regex Aspose.Cells | Aspose.Cells post‑processing validation for smart markers in a C# application
// Tags: smart marker placeholder validation Aspose.Cells | WorkbookDesigner processed workbook verification | regex based smart marker detection in Excel | C# scan worksheet cells for &= markers | post‑processing smart marker check Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace SmartMarkerValidation
{
    // The example loads a template workbook, assigns a DataTable as the data source for smart markers, runs WorkbookDesigner.Process to replace them, saves the result, and then iterates through each worksheet's used cells with a compiled regex ("&=\w+") to ensure no smart marker placeholders remain, reporting any that are found.
    class Program
    {
        // Pattern that matches typical Aspose.Cells smart marker placeholders (e.g., &=FieldName)
        private static readonly Regex SmartMarkerRegex = new Regex(@"&=\w+", RegexOptions.Compiled);

        static void Main(string[] args)
        {
            // Paths to the template workbook and the output workbook
            const string templatePath = "template.xlsx";
            const string outputPath = "output_processed.xlsx";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
            {
                Console.Error.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                Environment.Exit(1);
            }

            try
            {
                // Load the template workbook
                Workbook workbook = new Workbook(templatePath);

                // Create a data source (DataTable) that matches the smart markers in the template
                DataTable dataTable = CreateSampleDataTable();

                // Initialize WorkbookDesigner with the loaded workbook
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Assign the data source to the designer (the name "Data" can be used in the template)
                designer.SetDataSource("Data", dataTable);

                // Optional: If the template uses a separate variables worksheet, set its name
                // designer.VariablesWorksheetName = "Variables";

                // Process the smart markers
                designer.Process();

                // Save the processed workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook processed and saved to \"{outputPath}\".");

                // Validate that no smart marker placeholders remain
                bool markersFound = ValidateNoSmartMarkers(workbook, out string report);

                if (markersFound)
                {
                    Console.Error.WriteLine("Validation Failed: Unreplaced smart marker placeholders were found:");
                    Console.Error.WriteLine(report);
                    Environment.Exit(2);
                }
                else
                {
                    Console.WriteLine("Validation Succeeded: No smart marker placeholders remain.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(3);
            }
        }

        private static DataTable CreateSampleDataTable()
        {
            DataTable table = new DataTable("Data");

            // Example columns – replace with actual field names from your template
            table.Columns.Add("Product", typeof(string));
            table.Columns.Add("Price", typeof(double));
            table.Columns.Add("Quantity", typeof(int));

            // Add sample rows
            table.Rows.Add("Apple", 1.20, 10);
            table.Rows.Add("Banana", 0.80, 15);
            table.Rows.Add("Orange", 1.50, 8);

            return table;
        }

        private static bool ValidateNoSmartMarkers(Workbook workbook, out string report)
        {
            bool found = false;
            System.Text.StringBuilder sb = new System.Text.StringBuilder();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Iterate through the used range to limit scanning to populated cells
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null || cell.Type != CellValueType.IsString)
                            continue;

                        string cellText = cell.StringValue;
                        if (string.IsNullOrEmpty(cellText))
                            continue;

                        // Check for the smart marker pattern
                        if (SmartMarkerRegex.IsMatch(cellText))
                        {
                            found = true;
                            sb.AppendLine($"Sheet \"{sheet.Name}\", Cell {cell.Name}: \"{cellText}\"");
                        }
                    }
                }
            }

            report = sb.ToString();
            return found;
        }
    }
}
