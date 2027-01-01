using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;

            // If the input file does not exist, create a sample workbook with duplicate rows
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("ColumnA");
                cells["B1"].PutValue("ColumnB");
                cells["C1"].PutValue("Other");

                // Sample data with duplicates in columns A and B
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue("X");

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["C3"].PutValue("Y");

                cells["A4"].PutValue("Apple");   // duplicate of row 2 (A & B)
                cells["B4"].PutValue(10);
                cells["C4"].PutValue("Z");

                cells["A5"].PutValue("Cherry");
                cells["B5"].PutValue(30);
                cells["C5"].PutValue("W");

                cells["A6"].PutValue("Banana"); // duplicate of row 3 (A & B)
                cells["B6"].PutValue(20);
                cells["C6"].PutValue("V");

                try
                {
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    throw;
                }
            }

            // Load the workbook (whether it was just created or already existed)
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"The input file \"{inputPath}\" could not be found.");

            workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cellsRange = worksheet.Cells;

            // Determine the used range
            int maxDataRow = cellsRange.MaxDataRow; // zero‑based index of the last row with data
            int totalRows = maxDataRow + 1;         // total rows including header (if any)

            // We are interested only in columns A (index 0) and B (index 1)
            int startRow = 0;          // start from the first row (including header)
            int startColumn = 0;       // column A
            int totalColumns = 2;      // columns A and B

            Console.WriteLine($"Removing duplicates based on columns A and B in range: rows 0‑{maxDataRow}, columns A‑B.");

            try
            {
                // Remove duplicates based on columns A and B (indexes 0 and 1)
                cellsRange.RemoveDuplicates(startRow, startColumn, totalRows, totalColumns, true, new int[] { 0, 1 });
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during duplicate removal: " + ex.Message);
                throw;
            }

            // Save the cleaned workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Duplicates removed. Cleaned workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save cleaned workbook: {ex.Message}");
                throw;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}