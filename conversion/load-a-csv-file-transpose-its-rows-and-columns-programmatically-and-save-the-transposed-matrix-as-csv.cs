// Title: C# example: transpose rows and columns of a CSV file using Aspose.Cells and save as a new CSV
// Common Searches: C# how to transpose a CSV file using Aspose.Cells workbook | Aspose.Cells example for swapping rows and columns of CSV data | save transposed CSV data with TxtSaveOptions in .NET | load CSV into Aspose.Cells and export transposed version | transpose matrix from CSV and write new CSV using Aspose.Cells C#
// Tags: Aspose.Cells transpose CSV rows to columns | C# load CSV into Aspose.Cells workbook | Aspose.Cells TxtSaveOptions CSV export | transpose matrix with Aspose.Cells cells API | save transposed worksheet as CSV in .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The sample checks for an input CSV (creates one if missing), loads it into an Aspose.Cells Workbook, determines the used range, creates a new workbook, copies each cell to its transposed position (destination[j,i] = source[i,j]), and saves the resulting worksheet as a CSV using TxtSaveOptions with a comma separator and UTF‑8 encoding.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file names
        const string inputCsv = "input.csv";
        const string outputCsv = "transposed.csv";

        try
        {
            // ------------------------------------------------------------
            // 1. Ensure an input CSV file exists (create a simple one if not)
            // ------------------------------------------------------------
            if (!File.Exists(inputCsv))
            {
                Console.WriteLine($"Input file \"{inputCsv}\" not found. Creating a sample CSV.");
                string[] sampleLines =
                {
                    "Name,Age,Country",
                    "Alice,30,USA",
                    "Bob,25,Canada",
                    "Charlie,28,UK"
                };
                File.WriteAllLines(inputCsv, sampleLines, Encoding.UTF8);
            }

            // ------------------------------------------------------------
            // 2. Load the CSV into an Aspose.Cells Workbook
            // ------------------------------------------------------------
            // Using default load options (CSV is detected automatically)
            Workbook sourceWorkbook = new Workbook(inputCsv);
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            Cells sourceCells = sourceSheet.Cells;

            // Determine the used range (rows and columns)
            int rowCount = sourceCells.MaxDataRow + 1;      // zero‑based index, so add 1
            int colCount = sourceCells.MaxDataColumn + 1;

            Console.WriteLine($"Loaded CSV with {rowCount} rows and {colCount} columns.");

            // ------------------------------------------------------------
            // 3. Create a new workbook for the transposed data
            // ------------------------------------------------------------
            Workbook transposedWorkbook = new Workbook();
            // Remove the default empty sheet and add a fresh one
            transposedWorkbook.Worksheets.Clear();
            int newSheetIndex = transposedWorkbook.Worksheets.Add();
            Worksheet transposedSheet = transposedWorkbook.Worksheets[newSheetIndex];
            Cells transposedCells = transposedSheet.Cells;

            // ------------------------------------------------------------
            // 4. Transpose: destination[j,i] = source[i,j]
            // ------------------------------------------------------------
            for (int i = 0; i < rowCount; i++)
            {
                for (int j = 0; j < colCount; j++)
                {
                    // Retrieve the value from the source cell (handles numbers, strings, dates, etc.)
                    object value = sourceCells[i, j].Value;
                    // Put the same value into the transposed position
                    transposedCells[j, i].PutValue(value);
                }
            }

            // ------------------------------------------------------------
            // 5. Save the transposed workbook as CSV
            // ------------------------------------------------------------
            TxtSaveOptions saveOptions = new TxtSaveOptions
            {
                Separator = ',',               // Use comma as delimiter
                Encoding = Encoding.UTF8,      // UTF‑8 encoding
                ExportAllSheets = false,       // Only the active sheet (our transposed sheet)
                TrimLeadingBlankRowAndColumn = true
            };

            transposedWorkbook.Save(outputCsv, saveOptions);
            Console.WriteLine($"Transposed CSV saved to \"{outputCsv}\".");
        }
        catch (Exception ex)
        {
            // Any exception is reported to the console – no failures are hidden.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
