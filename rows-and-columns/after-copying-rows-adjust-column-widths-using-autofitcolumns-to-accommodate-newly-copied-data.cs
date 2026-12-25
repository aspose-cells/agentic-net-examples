using System;
using System.IO;
using Aspose.Cells;

namespace RowCopyAndAutoFitDemo
{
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

                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    // Populate some sample data in rows 0‑2
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Description");
                    ws.Cells["C1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue("Fresh red apple from the orchard");
                    ws.Cells["C2"].PutValue(1.25);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue("Ripe yellow bananas, sweet and soft");
                    ws.Cells["C3"].PutValue(0.80);
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define source row index, destination row index and number of rows to copy
                int sourceRowIndex = 0;          // Row 0 (first row) – header row
                int destinationRowIndex = 5;    // Row 5 – where we want to paste the copied rows
                int rowCount = 3;               // Number of rows to copy (header + two data rows)

                Console.WriteLine($"Copying {rowCount} rows from row {sourceRowIndex} to row {destinationRowIndex}...");

                // Perform the copy operation row by row
                try
                {
                    for (int i = 0; i < rowCount; i++)
                    {
                        // CopyRow(sourceCells, sourceRowIndex, destinationRowIndex)
                        cells.CopyRow(cells, sourceRowIndex + i, destinationRowIndex + i);
                    }
                    Console.WriteLine("Rows copied successfully.");
                }
                catch (Exception copyEx)
                {
                    Console.WriteLine("Error during row copy:");
                    Console.WriteLine(copyEx.ToString());
                    throw; // re‑throw to be caught by outer handler
                }

                // After copying, adjust column widths to fit the new data
                Console.WriteLine("Auto-fitting all columns to accommodate copied data...");
                worksheet.AutoFitColumns();

                // Optionally, display the new column widths
                for (int col = 0; col <= cells.MaxColumn; col++)
                {
                    double width = cells.GetColumnWidth(col);
                    Console.WriteLine($"Column {CellsHelper.ColumnIndexToName(col)} width after AutoFit: {width}");
                }

                // Ensure the directory for the output file exists
                try
                {
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.ToString());
                }
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}