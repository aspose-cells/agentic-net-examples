// Title: Validate numeric columns in a CSV using Aspose.Cells for .NET and create a detailed log
// Common Searches: Aspose.Cells C# validate numeric values in specific CSV columns | How to log non‑numeric cells when reading a CSV with Aspose.Cells | Check cell data types after loading a CSV workbook with Aspose.Cells .NET | C# verify numeric columns in a CSV and write error report using Aspose.Cells | Detect and report invalid numeric data in CSV files with Aspose.Cells
// Tags: numeric column validation with Aspose.Cells CSV | Aspose.Cells load CSV workbook | cell data type checking Aspose.Cells C# | CSV validation log generation Aspose.Cells | custom IsNumeric implementation Aspose.Cells

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace CsvNumericValidation
{
    // The example loads a CSV file into an Aspose.Cells Workbook, specifies zero‑based column indexes that must contain numeric data, iterates through each row to verify cell values with a custom IsNumeric method, logs any non‑numeric occurrences with row, column and cell address details, and writes a comprehensive validation report to a text file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the CSV file – adjust as needed.
            const string csvPath = "input.csv";

            // Path to the validation log file.
            const string logPath = "validation_log.txt";

            // Define which zero‑based column indexes must contain numeric values.
            // Example: columns B (index 1) and C (index 2) are expected to be numeric.
            int[] numericColumns = new int[] { 1, 2 };

            // Prepare the log.
            var logLines = new List<string>();
            logLines.Add($"Validation started at {DateTime.Now}");
            logLines.Add($"CSV file: {Path.GetFullPath(csvPath)}");
            logLines.Add($"Numeric columns (0‑based indexes): {string.Join(", ", numericColumns)}");
            logLines.Add(string.Empty);

            try
            {
                // Ensure the CSV file exists before attempting to load it.
                if (!File.Exists(csvPath))
                    throw new FileNotFoundException("CSV file not found.", csvPath);

                // Load the CSV file into a workbook using LoadOptions for CSV format.
                var loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // Access the first worksheet (the CSV data is placed there).
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the last row that contains data.
                int maxRow = cells.MaxDataRow;

                // Iterate through each row and validate the required columns.
                for (int row = 0; row <= maxRow; row++)
                {
                    foreach (int col in numericColumns)
                    {
                        Cell cell = cells[row, col];
                        object rawValue = cell.Value;

                        // Skip empty cells – they are considered valid.
                        if (rawValue == null)
                            continue;

                        // Check whether the value is numeric.
                        if (!IsNumeric(rawValue))
                        {
                            string cellAddress = cell.Name; // e.g., "B5"
                            string message = $"Row {row + 1}, Column {col + 1} ({cellAddress}) contains non‑numeric value: \"{rawValue}\"";
                            Console.WriteLine(message);
                            logLines.Add(message);
                        }
                    }
                }

                logLines.Add(string.Empty);
                logLines.Add($"Validation completed at {DateTime.Now}");
            }
            catch (Exception ex)
            {
                string errorMsg = $"Error during processing: {ex.Message}";
                Console.WriteLine(errorMsg);
                logLines.Add(errorMsg);
            }
            finally
            {
                // Write the log to the file.
                try
                {
                    File.WriteAllLines(logPath, logLines);
                    Console.WriteLine($"Validation log written to: {Path.GetFullPath(logPath)}");
                }
                catch (Exception ioEx)
                {
                    Console.WriteLine($"Failed to write log file: {ioEx.Message}");
                }
            }
        }

        private static bool IsNumeric(object value)
        {
            if (value is sbyte || value is byte ||
                value is short || value is ushort ||
                value is int || value is uint ||
                value is long || value is ulong ||
                value is float || value is double ||
                value is decimal)
            {
                return true;
            }

            if (value is string str)
            {
                str = str.Trim();
                return double.TryParse(str, NumberStyles.Any, CultureInfo.InvariantCulture, out _);
            }

            return false;
        }
    }
}
