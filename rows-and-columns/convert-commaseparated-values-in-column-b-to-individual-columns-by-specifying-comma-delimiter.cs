// Title: How to split comma‑separated values in Excel column B into separate columns using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# split cell containing CSV into multiple columns | Convert comma delimited string in Excel column to separate cells with Aspose.Cells | C# code to parse column B values and write each item to next columns using Aspose.Cells | Separate comma separated values in a worksheet column using Aspose.Cells library | Aspose.Cells example for splitting column data by delimiter and expanding columns
// Tags: split column values Aspose.Cells C# | comma delimiter parsing Excel Aspose.Cells | write split items to successive columns Aspose.Cells | process column B CSV text Aspose.Cells | expand delimited cell into multiple columns .NET

using System;
using System.IO;
using Aspose.Cells;

namespace CsvColumnSplitter
{
    // Loads an XLSX workbook, iterates each row in column B, splits the comma‑separated string, writes each part into consecutive cells starting at column C, optionally clears the original cell, and saves the result to a new file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the input file exists; if not, create a sample workbook
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample input file created at '{Path.GetFullPath(inputPath)}'.");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first sheet
                Cells cells = worksheet.Cells;

                // Determine the used range to know how many rows to process
                int maxRow = cells.MaxDataRow; // zero‑based index of the last row with data

                // Process each row in column B (index 1)
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell sourceCell = cells[row, 1]; // Column B
                    if (sourceCell == null || sourceCell.Type == CellValueType.IsNull)
                        continue; // skip empty rows

                    string csvText = sourceCell.StringValue;
                    if (string.IsNullOrEmpty(csvText))
                        continue; // nothing to split

                    // Split by comma (preserve empty entries)
                    string[] parts = csvText.Split(new[] { ',' }, StringSplitOptions.None);

                    // Write each part into successive columns starting from column C (index 2)
                    for (int i = 0; i < parts.Length; i++)
                    {
                        // Trim whitespace around each part (optional)
                        string value = parts[i].Trim();

                        // Put the value into the target cell
                        cells[row, 2 + i].PutValue(value);
                    }

                    // Optionally clear the original combined cell
                    // sourceCell.PutValue(string.Empty);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing completed. Output saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header
            c["A1"].PutValue("ID");
            c["B1"].PutValue("CombinedValues");

            // Sample rows
            c["A2"].PutValue(1);
            c["B2"].PutValue("Apple,Orange,Banana");

            c["A3"].PutValue(2);
            c["B3"].PutValue("Red,Green,Blue,Yellow");

            c["A4"].PutValue(3);
            c["B4"].PutValue("One,Two");

            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
