// Title: Case‑insensitive sort of column AF in an Excel workbook while converting numeric strings to numbers using Aspose.Cells for .NET (C#)
// Common Searches: c# aspnet sort excel column af case insensitive using Aspose.Cells | convert numeric string cells to numbers before sorting with Aspose.Cells C# | how to configure DataSorter for case‑insensitive sort on a specific column in Aspose.Cells | Aspose.Cells sort entire worksheet by column AF treating numeric strings as numbers | C# example of sorting Excel data with numeric conversion using Aspose.Cells
// Tags: Aspose.Cells DataSorter column sorting | numeric string conversion Aspose.Cells | C# Excel column AF sort | ignore case during sort Aspose.Cells | sort entire worksheet range Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsSortExample
{
    // The sample loads an Excel workbook, ensures column AF is within the used range, converts any string cells in that column that represent numbers into numeric values, configures Aspose.Cells' DataSorter for a case‑insensitive ascending sort on column AF, sorts the full used range, and saves the sorted workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "sorted.xlsx";

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first worksheet

                // Determine the used range of the worksheet
                int maxRow = worksheet.Cells.MaxDataRow;       // zero‑based index of the last row with data
                int maxColumn = worksheet.Cells.MaxDataColumn; // zero‑based index of the last column with data

                // Column AF is the 32nd column (zero‑based index 31)
                const int columnAF = 31;

                // Ensure the column exists within the used range; if not, extend the range to include it
                if (columnAF > maxColumn)
                {
                    maxColumn = columnAF;
                }

                // Convert numeric strings in column AF to actual numbers
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = worksheet.Cells[row, columnAF];
                    if (cell.Type == CellValueType.IsString)
                    {
                        string text = cell.StringValue.Trim();
                        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                        {
                            // Replace the string with a numeric value
                            cell.PutValue(numericValue);
                        }
                    }
                }

                // Configure the DataSorter
                DataSorter sorter = workbook.DataSorter;
                sorter.CaseSensitive = false;                     // case‑insensitive sort
                sorter.Order1 = SortOrder.Ascending;              // sort order (ascending)
                sorter.Key1 = columnAF;                           // sort by column AF

                // Define the area to be sorted (entire used range)
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,
                    EndRow = maxRow,
                    StartColumn = 0,
                    EndColumn = maxColumn
                };

                // Perform the sort
                sorter.Sort(worksheet.Cells, sortArea);

                // Save the sorted workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sorting completed successfully. Sorted file saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
