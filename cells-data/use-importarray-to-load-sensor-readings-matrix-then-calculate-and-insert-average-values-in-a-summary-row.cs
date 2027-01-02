using System;
using Aspose.Cells;

namespace SensorDataAverage
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Sample sensor readings matrix (rows: measurements, columns: sensors)
            // In a real scenario this could be read from a file, database, etc.
            double[,] sensorReadings = new double[,]
            {
                { 12.5,  8.3, 15.0 },
                { 13.2,  7.9, 14.8 },
                { 11.8,  9.1, 15.5 },
                { 12.9,  8.7, 14.9 }
            };

            // Import the array into the worksheet starting at cell A1 (row 0, column 0)
            // Cells.ImportArray(object[,] array, int firstRow, int firstColumn)
            worksheet.Cells.ImportArray(sensorReadings, 0, 0);

            // Determine the size of the imported matrix
            int rowCount = sensorReadings.GetLength(0);
            int colCount = sensorReadings.GetLength(1);

            // Calculate column-wise averages
            double[] columnAverages = new double[colCount];
            for (int col = 0; col < colCount; col++)
            {
                double sum = 0.0;
                for (int row = 0; row < rowCount; row++)
                {
                    sum += sensorReadings[row, col];
                }
                columnAverages[col] = sum / rowCount;
            }

            // Insert a summary row directly below the imported data
            int summaryRowIndex = rowCount; // zero‑based index, so this is the next row
            // Optional: label the first cell of the summary row
            worksheet.Cells[summaryRowIndex, 0].PutValue("Average");

            // Write the average values into the summary row (starting from column 1 if label occupies column 0)
            for (int col = 0; col < colCount; col++)
            {
                // If you placed a label in column 0, shift averages one column right
                int targetColumn = col + 1;
                worksheet.Cells[summaryRowIndex, targetColumn].PutValue(columnAverages[col]);
            }

            // Auto‑fit columns for better visibility
            worksheet.AutoFitColumns();

            // Save the workbook to a file
            string outputPath = "SensorReadingsWithAverages.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}