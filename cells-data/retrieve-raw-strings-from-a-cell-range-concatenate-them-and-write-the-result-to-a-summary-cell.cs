// Title: Concatenate raw string values from a specified Excel range and write the combined text to a summary cell using Aspose.Cells for .NET (C#)
// Common Searches: asp.net concatenate values from a range of cells using Aspose.Cells C# | write concatenated string to a single cell in Excel with Aspose.Cells .NET | read raw string values from an Excel range and combine them using Aspose.Cells API | Aspose.Cells example for merging cell text into a summary cell in C# | how to create a Range object and concatenate its cell values with Aspose.Cells
// Tags: range concatenation Aspose.Cells C# | output concatenated text to designated cell Aspose.Cells | raw string extraction Aspose.Cells | range object creation Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsConcatenateRange
{
    // Loads an existing workbook (or creates a sample one), reads the raw string values from the range A2:A5, concatenates them with spaces, writes the combined text into cell B1, and saves the result as output.xlsx.
    class Program
    {
        // Input and output file names
        private const string InputFile = "input.xlsx";
        private const string OutputFile = "output.xlsx";

        // Define the range that contains the raw strings
        private const string SourceRangeAddress = "A2:A5";

        // Define the cell where the concatenated result will be written
        private const string SummaryCellAddress = "B1";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load or create the workbook
                Workbook workbook = LoadOrCreateWorkbook();

                // Get the first worksheet (you can modify to select a specific sheet)
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Create a range object for the source cells
                Aspose.Cells.Range sourceRange = cells.CreateRange(SourceRangeAddress);

                // Concatenate the raw string values from the range
                string concatenated = ConcatenateRangeValues(sourceRange);

                // Write the concatenated string to the summary cell
                cells[SummaryCellAddress].PutValue(concatenated);

                // Save the result
                workbook.Save(OutputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully processed '{InputFile}'.");
                Console.WriteLine($"Concatenated value written to {SummaryCellAddress}:");
                Console.WriteLine(concatenated);
                Console.WriteLine($"Result saved as '{OutputFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A <see cref="Workbook"/> instance ready for processing.</returns>
        private static Workbook LoadOrCreateWorkbook()
        {
            try
            {
                if (File.Exists(InputFile))
                {
                    // Load existing workbook
                    return new Workbook(InputFile);
                }
                else
                {
                    // Create a new workbook with sample data
                    Workbook wb = new Workbook();
                    Worksheet ws = wb.Worksheets[0];
                    Cells c = ws.Cells;

                    // Populate sample strings in the source range (A2:A5)
                    c["A2"].PutValue("First");
                    c["A3"].PutValue("Second");
                    c["A4"].PutValue("Third");
                    c["A5"].PutValue("Fourth");

                    // Save the sample workbook so the user can see the input file
                    wb.Save(InputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Input file '{InputFile}' not found. A sample workbook has been created.");
                    return wb;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to load or create the workbook:");
                Console.Error.WriteLine(ex.Message);
                throw;
            }
        }

        /// <param name="range">The <see cref="Aspose.Cells.Range"/> containing the cells to read.</param>
        /// <returns>A single string with all cell values concatenated, separated by a space.</returns>
        private static string ConcatenateRangeValues(Aspose.Cells.Range range)
        {
            StringBuilder sb = new StringBuilder();

            // Iterate through each cell in the range
            foreach (Cell cell in range)
            {
                // Retrieve the raw string value; Cell.StringValue returns the displayed string
                string value = cell.StringValue;

                // Skip empty strings
                if (!string.IsNullOrEmpty(value))
                {
                    if (sb.Length > 0)
                        sb.Append(' '); // separator (space). Change to any delimiter you need.

                    sb.Append(value);
                }
            }

            return sb.ToString();
        }
    }
}
