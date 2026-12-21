// Title: Read a pipe‑delimited TXT file, trim cell whitespace, and save as SpreadsheetML XML with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load txt file with custom pipe delimiter | how to trim whitespace from all cells after loading a text workbook using Aspose.Cells | export Aspose.Cells workbook to SpreadsheetML XML format in .NET | set TxtLoadOptions separator character for pipe‑delimited text in C# | convert pipe delimited text file to XML using Aspose.Cells without losing data
// Tags: TxtLoadOptions custom pipe delimiter | trim string cells Aspose.Cells | save workbook as SpreadsheetML XML | load pipe delimited text Aspose.Cells | Aspose.Cells UTF-8 encoding option

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace TxtToXmlExport
{
    // The example verifies the input TXT file, configures TxtLoadOptions with a pipe (|) separator and UTF‑8 encoding, loads the data into a Workbook, trims leading and trailing spaces from all string cells, and then saves the workbook as SpreadsheetML XML using SaveFormat.Xml.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input TXT file and output XML file
            string inputTxtPath = "input.txt";
            string outputXmlPath = "output.xml";

            // Define the custom delimiter used in the TXT file
            // Example: pipe character '|'
            char customDelimiter = '|';

            // Verify that the input file exists
            if (!File.Exists(inputTxtPath))
            {
                Console.WriteLine($"Error: Input file \"{inputTxtPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options for the TXT file
                TxtLoadOptions loadOptions = new TxtLoadOptions
                {
                    // Set the custom delimiter
                    Separator = customDelimiter,
                    // Optional: treat consecutive delimiters as one (depends on source data)
                    TreatConsecutiveDelimitersAsOne = false,
                    // Optional: keep the original text encoding (UTF-8 is common)
                    Encoding = Encoding.UTF8,
                    // Optional: if the first row contains headers, you can set HeaderRowsCount = 1
                    HeaderRowsCount = 0,
                    // Optional: limit rows/columns if you know the size (0 = no limit)
                    MaxRowCount = 0,
                    MaxColumnCount = 0
                };

                // Load the TXT file into a workbook using the specified options
                Workbook workbook = new Workbook(inputTxtPath, loadOptions);
                Console.WriteLine("TXT file loaded successfully.");

                // At this point the data is already split into cells according to the delimiter.
                // If additional processing is required (e.g., trimming spaces), it can be done here.
                // Example: trim leading/trailing spaces from all string cells.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;
                for (int row = 0; row < cells.MaxDataRow + 1; row++)
                {
                    for (int col = 0; col < cells.MaxDataColumn + 1; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString && cell.StringValue != null)
                        {
                            cell.PutValue(cell.StringValue.Trim());
                        }
                    }
                }

                // Export the workbook to XML (SpreadsheetML) format
                workbook.Save(outputXmlPath, SaveFormat.Xml);
                Console.WriteLine($"Workbook exported to XML successfully: {outputXmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
