// Title: How to create and use a custom dd/MM/yyyy date parser with PreferredParsers for CSV import in Aspose.Cells (C#)
// Common Searches: c# Aspose.Cells custom parser for dd/MM/yyyy dates in CSV files | set PreferredParsers for first column date format using TxtLoadOptions in Aspose.Cells | load CSV into Workbook with custom date format handling Aspose.Cells C# example | implement ICustomParser to parse dates in dd/MM/yyyy with Aspose.Cells | assign custom date parser to TxtLoadOptions for CSV loading in Aspose.Cells
// Tags: custom ICustomParser for dd/MM/yyyy dates | PreferredParsers configuration in TxtLoadOptions | CSV loading with custom date parser Aspose.Cells | C# date parsing in Aspose.Cells CSV import | Aspose.Cells custom date format handling

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomDateParserDemo
{
    // Custom parser that interprets dates in dd/MM/yyyy format
    // Demonstrates how to implement a DateParser class that implements ICustomParser to recognize dates in the dd/MM/yyyy pattern, assign it to the first column via the PreferredParsers array in TxtLoadOptions, load CSV content into a Workbook, and iterate through cells to display each cell's type and value, confirming correct DateTime conversion for the custom‑parsed column.
    public class DateParser : ICustomParser
    {
        private const string DateFormat = "dd/MM/yyyy";

        // Attempts to parse the string value into a DateTime object.
        public bool Parse(string value, out object result)
        {
            if (DateTime.TryParseExact(value, DateFormat, CultureInfo.InvariantCulture,
                                       DateTimeStyles.None, out DateTime dt))
            {
                result = dt;
                return true;
            }

            result = null;
            return false;
        }

        // Direct parsing method used by Aspose.Cells when Parse returns true.
        public object ParseObject(string value)
        {
            // This method is called only after Parse succeeded, so we can safely parse.
            return DateTime.ParseExact(value, DateFormat, CultureInfo.InvariantCulture);
        }

        // Returns a description of the format this parser handles.
        public string GetFormat()
        {
            return DateFormat;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Sample CSV data where the first column contains dates in dd/MM/yyyy format
            // and the second column contains regular text.
            string csvData = "\"25/12/2021\",Hello World\n\"01/01/2022\",Aspose Cells";

            // Convert the CSV string to a memory stream.
            using (MemoryStream stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(csvData)))
            {
                // Create load options for CSV format.
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv);

                // Assign the custom date parser to the first column.
                // The second column uses the default parser (null).
                loadOptions.PreferredParsers = new ICustomParser[] { new DateParser(), null };

                // Load the workbook using the custom parser configuration.
                Workbook workbook = new Workbook(stream, loadOptions);
                Cells cells = workbook.Worksheets[0].Cells;

                // Output the parsing results for each cell.
                for (int row = 0; row < 2; row++)
                {
                    for (int col = 0; col < 2; col++)
                    {
                        Cell cell = cells[row, col];
                        Console.Write($"R{row + 1}C{col + 1} - Type: {cell.Type}");

                        if (cell.Type == CellValueType.IsDateTime)
                        {
                            Console.WriteLine($", Value: {cell.DateTimeValue.ToString("yyyy-MM-dd")}");
                        }
                        else
                        {
                            Console.WriteLine($", Value: {cell.StringValue}");
                        }
                    }
                }
            }
        }
    }
}
