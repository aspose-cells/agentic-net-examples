using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Sample sensor readings matrix (rows: sensors, columns: readings)
            double[,] sensorData = new double[,]
            {
                { 10.5, 12.3, 11.8 },
                { 9.7, 10.2, 10.5 },
                { 13.0, 14.1, 13.5 }
            };

            int rows = sensorData.GetLength(0);
            int cols = sensorData.GetLength(1);

            // Import the matrix into the worksheet starting at cell A1
            // (using PutValue in a nested loop to avoid ImportArray overload issues)
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    sheet.Cells[r, c].PutValue(sensorData[r, c]);
                }
            }

            // Calculate averages for each column
            double[] columnAverages = new double[cols];
            for (int c = 0; c < cols; c++)
            {
                double sum = 0;
                for (int r = 0; r < rows; r++)
                {
                    sum += sensorData[r, c];
                }
                columnAverages[c] = sum / rows;
            }

            // Insert a summary row after the data
            int summaryRowIndex = rows; // zero‑based index, row after last data row

            // Write label "Average" in first column of summary row
            sheet.Cells[summaryRowIndex, 0].PutValue("Average");

            // Write average values starting from second column
            for (int c = 0; c < cols; c++)
            {
                sheet.Cells[summaryRowIndex, c + 1].PutValue(columnAverages[c]);
            }

            // Define output file path
            string outputPath = "SensorReadings.xlsx";

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}