// Title: How to create and use a custom dd/MM/yyyy date parser with Aspose.Cells TxtLoadOptions in C#
// Common Searches: C# Aspose.Cells custom ICustomParser for European date format in CSV files | Assign a custom date parser to TxtLoadOptions.PreferredParsers for dd/MM/yyyy values | Load CSV data with Aspose.Cells and parse dates using a custom parser | Implement ICustomParser to handle specific date patterns when loading workbooks | Parse dd/MM/yyyy dates from CSV using Aspose.Cells TxtLoadOptions
// Tags: custom ICustomParser implementation for date format | TxtLoadOptions PreferredParsers CSV loading | Aspose.Cells parse dd/MM/yyyy dates | C# load CSV with custom date parser | Excel workbook custom date handling

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCustomDateParserDemo
{
    // Custom parser that interprets dates in dd/MM/yyyy format
    // The example defines a DdMMyyyyParser that implements ICustomParser to recognize dates in the dd/MM/yyyy pattern. The parser is assigned to TxtLoadOptions.PreferredParsers, allowing Aspose.Cells to correctly interpret date strings when loading CSV data into a Workbook. The code then iterates through the loaded cells, demonstrating how dates are identified as DateTime values while other columns retain their default numeric parsing.
    public class DdMMyyyyParser : ICustomParser
    {
        // Try to parse the string value; return true if successful
        public bool Parse(string value, out object result)
        {
            // Attempt to parse using exact format dd/MM/yyyy
            if (DateTime.TryParseExact(value, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture,
                                       System.Globalization.DateTimeStyles.None, out DateTime dt))
            {
                result = dt;
                return true;
            }

            // If parsing fails, indicate failure
            result = null;
            return false;
        }

        // Direct parsing method used by Aspose.Cells internally
        public object ParseObject(string value)
        {
            // Reuse the Parse method logic
            if (Parse(value, out object result))
                return result;

            // Return the original string if parsing fails
            return value;
        }

        // Description of the format this parser handles
        public string GetFormat()
        {
            return "dd/MM/yyyy";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Sample CSV data where the first column contains dates in dd/MM/yyyy format
                // and the second column contains regular numbers.
                string csvData = "\"25/12/2022\",100\n\"01/01/2023\",200";

                // Create TxtLoadOptions for CSV format
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv);

                // Assign the custom date parser to the first column (index 0)
                loadOptions.PreferredParsers = new ICustomParser[] { new DdMMyyyyParser() };

                // Load the workbook from the CSV data using the custom parser
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(csvData)))
                {
                    Workbook workbook = new Workbook(ms, loadOptions);
                    Cells cells = workbook.Worksheets[0].Cells;

                    // Output the parsed results
                    for (int row = 0; row < 2; row++)
                    {
                        // Column 0 – expected to be DateTime
                        Cell dateCell = cells[row, 0];
                        Console.WriteLine($"Row {row + 1} Column A Type: {dateCell.Type}");
                        if (dateCell.Type == CellValueType.IsDateTime)
                            Console.WriteLine($"Row {row + 1} Column A Value: {dateCell.DateTimeValue:yyyy-MM-dd}");
                        else
                            Console.WriteLine($"Row {row + 1} Column A Raw Value: {dateCell.StringValue}");

                        // Column 1 – default parsing (should be numeric)
                        Cell numCell = cells[row, 1];
                        Console.WriteLine($"Row {row + 1} Column B Type: {numCell.Type}");
                        if (numCell.Type == CellValueType.IsNumeric)
                            Console.WriteLine($"Row {row + 1} Column B Value: {numCell.DoubleValue}");
                        else
                            Console.WriteLine($"Row {row + 1} Column B Raw Value: {numCell.StringValue}");

                        Console.WriteLine(new string('-', 40));
                    }
                }
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
