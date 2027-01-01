using System;
using Aspose.Cells;

namespace HideRowsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "HiddenRows.xlsx";

            try
            {
                // Create a new workbook (or load an existing one)
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet
                    Worksheet worksheet = workbook.Worksheets[0];
                    worksheet.Name = "DataSheet";

                    // Populate sample data
                    for (int row = 0; row < 40; row++)
                    {
                        for (int col = 0; col < 5; col++)
                        {
                            worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // Hide rows 20 through 30 (Excel rows are 1‑based, API rows are 0‑based)
                    int startRowIndex = 20 - 1; // 19
                    int endRowIndex   = 30 - 1; // 29

                    for (int i = startRowIndex; i <= endRowIndex; i++)
                    {
                        // Use the correct property to hide a row
                        worksheet.Cells.Rows[i].IsHidden = true;
                    }

                    // Save the workbook with hidden rows
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Rows {startRowIndex + 1}–{endRowIndex + 1} are hidden.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}