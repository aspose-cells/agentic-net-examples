// Title: C# – Load a CSV with Aspose.Cells, filter rows by a date column, and save the filtered data as HTML
// Common Searches: c# command line program to read a CSV, filter rows by a specific date and generate an HTML file using Aspose.Cells | how to import CSV with Aspose.Cells TxtLoadOptions and apply a DateTime filter before exporting | saving filtered CSV data as HTML with Aspose.Cells HtmlSaveOptions in .NET | Aspose.Cells example for copying header and filtered rows from a CSV workbook to an HTML report
// Tags: Aspose.Cells load CSV TxtLoadOptions | filter workbook rows by DateTime column Aspose.Cells | Aspose.Cells export workbook to HTML | parse Excel serial dates Aspose.Cells | C# command line CSV to HTML conversion

using System;
using System.IO;
using System.Globalization;
using Aspose.Cells;

// The sample loads a CSV file using Aspose.Cells TxtLoadOptions, reads a command‑line date filter, copies the header row, iterates through data rows extracting dates (handling string, DateTime, and Excel serial formats), copies rows that meet the filter condition into a new workbook, and saves the filtered workbook as an HTML file with HtmlSaveOptions.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length != 3)
        {
            Console.WriteLine("Usage: Program <inputCsvPath> <outputHtmlPath> <filterDate(yyyy-MM-dd)>");
            return;
        }

        string inputCsvPath = args[0];
        string outputHtmlPath = args[1];
        string filterDateString = args[2];

        // Verify input CSV exists
        if (!File.Exists(inputCsvPath))
        {
            Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
            return;
        }

        // Parse filter date
        if (!DateTime.TryParseExact(filterDateString, "yyyy-MM-dd", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out DateTime filterDate))
        {
            Console.WriteLine($"Error: Unable to parse filter date \"{filterDateString}\". Expected format: yyyy-MM-dd");
            return;
        }

        try
        {
            // Load CSV using TxtLoadOptions (explicit CSV format)
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv);
            Workbook sourceWorkbook = new Workbook(inputCsvPath, loadOptions);
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            Cells sourceCells = sourceSheet.Cells;

            // Index of the column that contains the date (adjust as needed)
            int dateColumnIndex = 0;

            // Create workbook for filtered data
            Workbook filteredWorkbook = new Workbook();
            Worksheet filteredSheet = filteredWorkbook.Worksheets[0];
            Cells filteredCells = filteredSheet.Cells;

            int filteredRow = 0; // Row pointer in filtered sheet

            // Copy header row (assumed first row)
            int maxColumn = sourceCells.MaxColumn + 1; // inclusive count
            for (int col = 0; col < maxColumn; col++)
            {
                filteredCells[filteredRow, col].PutValue(sourceCells[0, col].Value);
            }
            filteredRow++;

            // Iterate over data rows (skip header)
            for (int row = 1; row <= sourceCells.MaxRow; row++)
            {
                Cell dateCell = sourceCells[row, dateColumnIndex];
                DateTime cellDate = DateTime.MinValue; // default assignment
                bool isDate = false;

                // Determine cell type and extract DateTime
                if (dateCell.Type == CellValueType.IsDateTime)
                {
                    cellDate = dateCell.DateTimeValue;
                    isDate = true;
                }
                else if (dateCell.Type == CellValueType.IsString)
                {
                    isDate = DateTime.TryParse(dateCell.StringValue, out cellDate);
                }
                else if (dateCell.Type == CellValueType.IsNumeric)
                {
                    // Numeric dates are stored as Excel serial numbers
                    cellDate = dateCell.DateTimeValue;
                    isDate = true;
                }

                if (!isDate)
                    continue; // Skip rows without a valid date

                // Apply filter condition
                if (cellDate >= filterDate)
                {
                    for (int col = 0; col < maxColumn; col++)
                    {
                        filteredCells[filteredRow, col].PutValue(sourceCells[row, col].Value);
                    }
                    filteredRow++;
                }
            }

            // Inform if no data rows matched
            if (filteredRow == 1) // only header present
            {
                Console.WriteLine("No rows matched the filter criteria.");
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputHtmlPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Save filtered workbook as HTML
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            // Title property is not available in some versions; omitted for compatibility
            filteredWorkbook.Save(outputHtmlPath, htmlOptions);

            Console.WriteLine($"Filtered HTML file saved to \"{outputHtmlPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
