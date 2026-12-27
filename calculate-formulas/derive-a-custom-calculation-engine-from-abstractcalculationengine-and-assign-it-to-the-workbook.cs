using System;
using System.IO;
using Aspose.Cells;

namespace CustomCalculationEngineDemo
{
    // Simple helper class for cell operations (not a custom calculation engine)
    public class MyCalculationEngine
    {
        private readonly Workbook _workbook;

        // Constructor receives the workbook instance
        public MyCalculationEngine(Workbook workbook)
        {
            _workbook = workbook ?? throw new ArgumentNullException(nameof(workbook));
        }

        // Perform calculation using the workbook's built‑in calculation method
        public void Calculate(CalculationData data)
        {
            if (data?.Worksheet == null)
                throw new ArgumentNullException(nameof(data));

            // Recalculate all formulas in the workbook that contains the worksheet
            data.Worksheet.Workbook.CalculateFormula();
        }

        // Retrieve a single cell value
        public object GetCellValue(CalculationData data, int row, int column)
        {
            if (data?.Worksheet == null)
                throw new ArgumentNullException(nameof(data));

            return data.Worksheet.Cells[row, column].Value;
        }

        // Set a single cell value
        public void SetCellValue(CalculationData data, int row, int column, object value)
        {
            if (data?.Worksheet == null)
                throw new ArgumentNullException(nameof(data));

            data.Worksheet.Cells[row, column].Value = value;
        }

        // Retrieve a rectangular range of values
        public object[,] GetRangeValue(CalculationData data, int firstRow, int firstColumn, int totalRows, int totalColumns)
        {
            if (data?.Worksheet == null)
                throw new ArgumentNullException(nameof(data));

            var values = new object[totalRows, totalColumns];
            for (int i = 0; i < totalRows; i++)
            {
                for (int j = 0; j < totalColumns; j++)
                {
                    values[i, j] = data.Worksheet.Cells[firstRow + i, firstColumn + j].Value;
                }
            }
            return values;
        }

        // Set a rectangular range of values
        public void SetRangeValue(CalculationData data, int firstRow, int firstColumn, int totalRows, int totalColumns, object[,] values)
        {
            if (data?.Worksheet == null)
                throw new ArgumentNullException(nameof(data));

            for (int i = 0; i < totalRows; i++)
            {
                for (int j = 0; j < totalColumns; j++)
                {
                    data.Worksheet.Cells[firstRow + i, firstColumn + j].Value = values[i, j];
                }
            }
        }
    }

    // Placeholder for calculation data; adjust as needed in real scenarios
    public class CalculationData
    {
        public Worksheet Worksheet { get; set; }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                var workbook = new Workbook();

                // Example usage: set some values and calculate
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].Formula = "5+3";
                sheet.Cells["A2"].Formula = "A1*2";

                // Trigger calculation using the default engine
                workbook.CalculateFormula();

                // Determine output path and ensure directory exists
                string outputPath = "CustomEngineResult.xlsx";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? Directory.GetCurrentDirectory();

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}