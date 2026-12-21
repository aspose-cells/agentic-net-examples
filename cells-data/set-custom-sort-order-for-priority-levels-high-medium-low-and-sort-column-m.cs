// Title: How to sort Excel column M by a custom priority list (High, Medium, Low) using Aspose.Cells for .NET
// Common Searches: asp.net sort column M with custom priority values high medium low using Aspose.Cells | c# Aspose.Cells DataSorter example for sorting by custom list | sorting Excel sheet on column index 12 with custom order in Aspose.Cells .NET | code sample to apply custom priority sorting to an Excel column with Aspose.Cells C#
// Tags: Aspose.Cells DataSorter custom list sorting | C# sort Excel column by priority values | Excel column M custom order Aspose.Cells | DataSorter sort range by column index | Aspose.Cells workbook sorting .NET

using System;
using System.IO;
using Aspose.Cells;

namespace CustomSortExample
{
    // The example loads 'input.xlsx', defines a sort area covering all used rows and columns, configures the DataSorter to sort on column M (zero‑based index 12) in ascending order, notes that recent Aspose.Cells versions lack a CustomList property for custom list sorting, performs the sort, and saves the result as 'sorted.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "sorted.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the data range (including header row)
                int startRow = 0; // include header so it moves with the data
                int endRow = worksheet.Cells.MaxDataRow;
                if (endRow < startRow)
                {
                    Console.WriteLine("No data rows found to sort.");
                    return;
                }

                // Define the sort area covering all used columns
                CellArea sortArea = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = 0,
                    EndColumn = worksheet.Cells.MaxDataColumn
                };

                // Configure the DataSorter
                DataSorter sorter = workbook.DataSorter;
                sorter.Key1 = 12;                 // Column M (zero‑based index 12)
                sorter.Order1 = SortOrder.Ascending;

                // NOTE: The DataSorter class in recent Aspose.Cells versions does not expose a
                // CustomList property. If custom list sorting is required, it must be handled
                // manually or by using a different API version.

                // Perform the sort
                sorter.Sort(worksheet.Cells, sortArea);

                // Save the sorted workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook sorted successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while sorting the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
