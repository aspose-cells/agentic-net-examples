using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string workbookPath = "ExistingWorkbook.xlsx";
            const string csvPath = "DataFile.csv";
            const string resultPath = "Result.xlsx";

            // Ensure the workbook file exists; if not, create a new workbook.
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
            }
            else
            {
                workbook = new Workbook(); // creates a default workbook with one sheet
            }

            // Access the target worksheet (first sheet in this example)
            Worksheet worksheet = workbook.Worksheets[0];

            // Verify the CSV file exists before attempting import
            if (File.Exists(csvPath))
            {
                // Starting cell D4 (row index 3, column index 3)
                int startRow = 3;
                int startColumn = 3;

                // Read CSV lines
                string[] lines = File.ReadAllLines(csvPath);
                for (int i = 0; i < lines.Length; i++)
                {
                    // Simple CSV split; adjust if your CSV contains quoted commas
                    string[] values = lines[i].Split(',');

                    for (int j = 0; j < values.Length; j++)
                    {
                        // Trim possible surrounding quotes and whitespace
                        string cellValue = values[j].Trim().Trim('\"');
                        worksheet.Cells[startRow + i, startColumn + j].PutValue(cellValue);
                    }
                }
            }
            else
            {
                Console.WriteLine($"CSV file not found: {csvPath}");
            }

            // Save the workbook as an XLSX file
            workbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {resultPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}