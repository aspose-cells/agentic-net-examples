using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSortByHelperColumn
{
    class Program
    {
        /// <summary>
        /// Sorts rows in a worksheet based on a helper column that concatenates FirstName and LastName.
        /// The input workbook must contain at least two columns:
        ///   Column A (index 0) – First Name
        ///   Column B (index 1) – Last Name
        /// The program will create a temporary helper column (C) with the concatenated value,
        /// sort the data range by that column, and finally remove the helper column.
        /// </summary>
        /// <param name="args">
        /// args[0] – path to the input Excel file (e.g., "input.xlsx").
        /// args[1] – optional path for the output file (default: "sorted_output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsSortByHelperColumn <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "sorted_output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

                // Determine the used range
                int startRow = sheet.Cells.MinRow;          // usually 0 (including header)
                int endRow = sheet.Cells.MaxRow;            // last row with data
                int startColumn = sheet.Cells.MinColumn;    // usually 0
                int endColumn = sheet.Cells.MaxColumn;      // last column with data

                // Define the index for the helper column (append after the last used column)
                int helperColumnIndex = endColumn + 1;

                // Populate the helper column with concatenated FirstName + LastName
                // Assuming FirstName is in column 0 and LastName in column 1
                for (int row = startRow + 1; row <= endRow; row++) // skip header row
                {
                    string firstName = sheet.Cells[row, 0].StringValue ?? string.Empty;
                    string lastName  = sheet.Cells[row, 1].StringValue ?? string.Empty;
                    string concatenated = firstName + lastName;
                    sheet.Cells[row, helperColumnIndex].PutValue(concatenated);
                }

                // Also fill the header for the helper column (optional)
                sheet.Cells[startRow, helperColumnIndex].PutValue("FullNameHelper");

                // Update the sort range to include the helper column
                CellArea sortArea = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = startColumn,
                    EndColumn = helperColumnIndex // include helper column
                };

                // Configure the DataSorter
                DataSorter sorter = workbook.DataSorter;
                sorter.Order1 = SortOrder.Ascending;   // sort ascending
                sorter.Key1 = helperColumnIndex;       // sort by helper column
                sorter.HasHeaders = true;              // first row is a header

                // Perform the sort
                sorter.Sort(sheet.Cells, sortArea);

                // Remove the helper column after sorting
                sheet.Cells.DeleteColumn(helperColumnIndex);

                // Save the result
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sorting completed successfully. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}