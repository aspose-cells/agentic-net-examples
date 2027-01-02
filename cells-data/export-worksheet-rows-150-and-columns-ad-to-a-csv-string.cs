using System;
using System.Data;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorksheetToCsv
{
    class Program
    {
        /// <summary>
        /// Exports rows 1‑50 and columns A‑D of the first worksheet in an Excel file to a CSV string.
        /// </summary>
        /// <param name="args">
        /// args[0] – Path to the source Excel file (required).
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
            {
                Console.WriteLine("Usage: ExportWorksheetToCsv <ExcelFilePath>");
                return;
            }

            string excelPath = args[0];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: File not found – \"{excelPath}\"");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(excelPath);

                // Optional: set the FileName property (helps with external references)
                workbook.FileName = Path.GetFileName(excelPath);

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range covering rows 1‑50 and columns A‑D (A1:D50)
                // Use fully qualified type to avoid conflict with System.Range
                Aspose.Cells.Range exportRange = worksheet.Cells.CreateRange("A1:D50");

                // Export the range to a DataTable
                DataTable dataTable = exportRange.ExportDataTable();

                // Build CSV string from the DataTable
                string csv = ConvertDataTableToCsv(dataTable);

                // Output the CSV string to the console
                Console.WriteLine("=== CSV Output (Rows 1‑50, Columns A‑D) ===");
                Console.WriteLine(csv);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while exporting to CSV: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts a DataTable to a CSV formatted string.
        /// Handles proper escaping of commas, quotes, and newlines according to RFC 4180.
        /// </summary>
        /// <param name="table">The DataTable to convert.</param>
        /// <returns>A CSV formatted string.</returns>
        private static string ConvertDataTableToCsv(DataTable table)
        {
            if (table == null)
                throw new ArgumentNullException(nameof(table));

            StringBuilder sb = new StringBuilder();

            // Optional: include header row (column names)
            // Uncomment the following block if headers are required.
            /*
            for (int i = 0; i < table.Columns.Count; i++)
            {
                sb.Append(EscapeCsvValue(table.Columns[i].ColumnName));
                if (i < table.Columns.Count - 1)
                    sb.Append(',');
            }
            sb.AppendLine();
            */

            foreach (DataRow row in table.Rows)
            {
                for (int i = 0; i < table.Columns.Count; i++)
                {
                    object value = row[i];
                    string valueString = value?.ToString() ?? string.Empty;
                    sb.Append(EscapeCsvValue(valueString));

                    if (i < table.Columns.Count - 1)
                        sb.Append(',');
                }
                sb.AppendLine();
            }

            return sb.ToString();
        }

        /// <summary>
        /// Escapes a single CSV field according to RFC 4180.
        /// Fields containing commas, double quotes, or line breaks are enclosed in double quotes,
        /// and double quotes inside the field are escaped by doubling them.
        /// </summary>
        /// <param name="field">The field value to escape.</param>
        /// <returns>The escaped field.</returns>
        private static string EscapeCsvValue(string field)
        {
            if (field.Contains("\""))
                field = field.Replace("\"", "\"\"");

            bool mustQuote = field.Contains(",") || field.Contains("\r") || field.Contains("\n") || field.Contains("\"");
            if (mustQuote)
                field = $"\"{field}\"";

            return field;
        }
    }
}