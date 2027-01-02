using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace ConvertTextToNumericDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input text file containing mixed textual and numeric data
            string inputFilePath = "input.txt";

            // Ensure the input file exists; if not, create a sample file
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Input file \"{inputFilePath}\" not found. Creating a sample file.");
                File.WriteAllLines(inputFilePath, new[]
                {
                    "Name,Age,Salary,StartDate",
                    "Alice,30,55000.75,2021-03-15",
                    "Bob,27,48000,2020-07-01",
                    "Charlie,35,72000.5,2019-11-20",
                    "Diana,28,61000,2022-01-10"
                });
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Read the input file line by line
            string[] lines;
            try
            {
                lines = File.ReadAllLines(inputFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading input file: {ex.Message}");
                return;
            }

            for (int rowIndex = 0; rowIndex < lines.Length; rowIndex++)
            {
                // Split each line by commas (CSV format)
                string[] columns = lines[rowIndex].Split(',');

                for (int colIndex = 0; colIndex < columns.Length; colIndex++)
                {
                    string rawValue = columns[colIndex].Trim();

                    // Try to convert the textual representation to a numeric type
                    // Order of checks: Int32 -> Double -> DateTime -> fallback to string
                    if (int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int intResult))
                    {
                        cells[rowIndex, colIndex].PutValue(intResult);
                    }
                    else if (double.TryParse(rawValue, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double doubleResult))
                    {
                        cells[rowIndex, colIndex].PutValue(doubleResult);
                    }
                    else if (DateTime.TryParse(rawValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dateResult))
                    {
                        cells[rowIndex, colIndex].PutValue(dateResult);
                        // Apply a date format for better display
                        Style style = cells[rowIndex, colIndex].GetStyle();
                        style.Custom = "yyyy-mm-dd";
                        cells[rowIndex, colIndex].SetStyle(style);
                    }
                    else
                    {
                        // Keep the original text
                        cells[rowIndex, colIndex].PutValue(rawValue);
                    }
                }
            }

            // Auto-fit columns for readability
            worksheet.AutoFitColumns();

            // Save the workbook to an Excel file
            string outputFilePath = "output.xlsx";
            try
            {
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
                return;
            }

            // Display the resulting cell types and values in the console
            Console.WriteLine("\nResulting cell contents:");
            for (int row = 0; row < lines.Length; row++)
            {
                for (int col = 0; col < cells.MaxColumn; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null) continue;

                    string displayValue;
                    switch (cell.Type)
                    {
                        case CellValueType.IsNumeric:
                            displayValue = cell.DoubleValue.ToString(CultureInfo.InvariantCulture);
                            break;
                        case CellValueType.IsString:
                            displayValue = $"\"{cell.StringValue}\"";
                            break;
                        case CellValueType.IsDateTime:
                            displayValue = cell.DateTimeValue.ToString("yyyy-MM-dd");
                            break;
                        default:
                            displayValue = cell.Value?.ToString() ?? "null";
                            break;
                    }

                    Console.Write($"{displayValue}\t");
                }
                Console.WriteLine();
            }

            // Demonstrate using TxtLoadOptions with ConvertNumericData = true
            // This shows an alternative approach where Aspose.Cells performs the conversion automatically.
            Console.WriteLine("\nLoading the same file using TxtLoadOptions with ConvertNumericData = true:");
            TxtLoadOptions txtOptions = new TxtLoadOptions
            {
                ConvertNumericData = true,
                ConvertDateTimeData = true,
                Separator = ','
            };

            Workbook autoConvertWorkbook;
            try
            {
                // Load the text file with the specified options via the constructor
                autoConvertWorkbook = new Workbook(inputFilePath, txtOptions);
                Worksheet autoSheet = autoConvertWorkbook.Worksheets[0];
                Cells autoCells = autoSheet.Cells;

                // Output a few cells to verify automatic conversion
                Console.WriteLine($"A2 (Name): {autoCells["A2"].StringValue}");
                Console.WriteLine($"B2 (Age)  : {autoCells["B2"].IntValue} (Type: {autoCells["B2"].Type})");
                Console.WriteLine($"C2 (Salary): {autoCells["C2"].DoubleValue} (Type: {autoCells["C2"].Type})");
                Console.WriteLine($"D2 (StartDate): {autoCells["D2"].DateTimeValue:yyyy-MM-dd} (Type: {autoCells["D2"].Type})");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading with TxtLoadOptions: {ex.Message}");
            }
        }
    }
}