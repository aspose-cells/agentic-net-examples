using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsInsertRowsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook(); // creates a default workbook with one worksheet

                    // Populate some sample data in the first worksheet for demonstration
                    Worksheet ws = workbook.Worksheets[0];
                    for (int row = 0; row < 20; row++)
                    {
                        ws.Cells[row, 0].PutValue($"Row {row + 1} Column A");
                        ws.Cells[row, 1].PutValue($"Row {row + 1} Column B");
                    }

                    // Save the sample workbook so the user can see the original state if desired
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Access the first worksheet (you can change the index or name as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Row index is zero‑based. Position ten corresponds to index 9.
                int insertAtRowIndex = 9;
                int rowsToInsert = 5;

                // Ensure the index is within the current row count range (it can be equal to the count to append)
                if (insertAtRowIndex < 0 || insertAtRowIndex > worksheet.Cells.MaxDataRow + 1)
                {
                    Console.WriteLine($"Warning: Insert position {insertAtRowIndex + 1} is outside the current data range. Adjusting to end of sheet.");
                    insertAtRowIndex = worksheet.Cells.MaxDataRow + 1;
                }

                Console.WriteLine($"Inserting {rowsToInsert} rows at position {insertAtRowIndex + 1} (zero‑based index {insertAtRowIndex})...");

                // Insert rows – this shifts existing rows downward
                worksheet.Cells.InsertRows(insertAtRowIndex, rowsToInsert);

                // Optional: Populate the newly inserted rows with placeholder text to verify insertion
                for (int i = 0; i < rowsToInsert; i++)
                {
                    int targetRow = insertAtRowIndex + i;
                    worksheet.Cells[targetRow, 0].PutValue($"Inserted Row {targetRow + 1}");
                    worksheet.Cells[targetRow, 1].PutValue($"Inserted Row {targetRow + 1}");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Rows inserted successfully. Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}