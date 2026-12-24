using System;
using System.IO;
using Aspose.Cells;

namespace HideZerosBeyondRow100
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a new one if the file is missing
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    // Sample data: column A with numbers, column B with zeros
                    for (int i = 0; i < 105; i++)
                    {
                        ws.Cells[i, 0].PutValue(i);
                        ws.Cells[i, 1].PutValue(0);
                    }
                    Console.WriteLine("Input file not found. Created a new workbook with sample data.");
                }

                Worksheet worksheet = workbook.Worksheets[0];

                int lastRow = worksheet.Cells.MaxDataRow;
                int lastColumn = worksheet.Cells.MaxDataColumn;

                // Zero‑based index; row 100 corresponds to Excel row 101
                const int firstRowToHide = 100;

                if (lastRow >= firstRowToHide)
                {
                    // Style that hides zero values
                    Style hideZeroStyle = workbook.CreateStyle();
                    hideZeroStyle.Custom = "0;-0;;@";

                    int rowsCount = lastRow - firstRowToHide + 1;
                    int columnsCount = lastColumn + 1;

                    // Fully qualify Range to avoid ambiguity with System.Range
                    Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange(firstRowToHide, 0, rowsCount, columnsCount);

                    // Apply the style (use All to include the number format)
                    StyleFlag flag = new StyleFlag { All = true };
                    targetRange.ApplyStyle(hideZeroStyle, flag);

                    Console.WriteLine($"Zero values hidden for rows {firstRowToHide + 1} to {lastRow + 1}.");
                }
                else
                {
                    Console.WriteLine("Workbook has 100 rows or fewer; no changes applied.");
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}