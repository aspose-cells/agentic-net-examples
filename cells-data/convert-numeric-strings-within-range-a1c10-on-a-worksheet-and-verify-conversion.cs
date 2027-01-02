using System;
using System.Globalization;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for the input and output workbooks
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Ensure the input file exists; if not, create a sample workbook
        if (!System.IO.File.Exists(inputPath))
        {
            CreateSampleWorkbook(inputPath);
            Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
        }

        // Load the workbook
        Workbook workbook = new Workbook(inputPath);
        Worksheet worksheet = workbook.Worksheets[0]; // first worksheet

        // Define the range to process: A1:C10 (rows 0-9, columns 0-2)
        const int startRow = 0;
        const int endRow = 9;
        const int startCol = 0;
        const int endCol = 2;

        Console.WriteLine("Starting conversion of numeric strings within range A1:C10...");

        // Iterate through each cell in the defined range
        for (int row = startRow; row <= endRow; row++)
        {
            for (int col = startCol; col <= endCol; col++)
            {
                Cell cell = worksheet.Cells[row, col];
                string originalString = cell.StringValue?.Trim();

                // Skip empty cells
                if (string.IsNullOrEmpty(originalString))
                {
                    Console.WriteLine($"Cell {cell.Name}: empty, skipped.");
                    continue;
                }

                // Try to parse the string as a double using invariant culture
                if (double.TryParse(originalString, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                {
                    // Convert the string to a numeric value
                    cell.PutValue(numericValue);
                    Console.WriteLine($"Cell {cell.Name}: \"{originalString}\" converted to numeric {numericValue}.");
                }
                else
                {
                    Console.WriteLine($"Cell {cell.Name}: \"{originalString}\" is not a numeric string, left unchanged.");
                }
            }
        }

        // Verification step: ensure cells that were converted are now of numeric type
        Console.WriteLine("\nVerification of conversion results:");
        bool allVerified = true;
        for (int row = startRow; row <= endRow; row++)
        {
            for (int col = startCol; col <= endCol; col++)
            {
                Cell cell = worksheet.Cells[row, col];
                string cellContent = cell.StringValue?.Trim();

                // If the original content was a numeric string, it should now be numeric
                if (!string.IsNullOrEmpty(cellContent) &&
                    double.TryParse(cellContent, NumberStyles.Any, CultureInfo.InvariantCulture, out _))
                {
                    // After conversion the cell type should be numeric
                    if (cell.Type != CellValueType.IsNumeric)
                    {
                        Console.WriteLine($"Verification failed for cell {cell.Name}: expected numeric type.");
                        allVerified = false;
                    }
                }
            }
        }

        Console.WriteLine(allVerified
            ? "All numeric strings were successfully converted."
            : "Some conversions did not result in numeric cell types.");

        // Save the modified workbook
        workbook.Save(outputPath);
        Console.WriteLine($"\nModified workbook saved to \"{outputPath}\".");
    }

    /// <summary>
    /// Creates a sample workbook with mixed string data in the range A1:C10.
    /// Numeric strings, regular strings, and empty cells are added for testing.
    /// </summary>
    private static void CreateSampleWorkbook(string filePath)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Populate A1:C10 with test data
        string[,] testData = new string[10, 3]
        {
            { "123",   "Hello",   ""      },
            { "45.67", "World",   "999"   },
            { "abc",   "0",       "3.1415"},
            { "",      "100",     "xyz"   },
            { "2000",  "",        "50"    },
            { "NaN",   "75.5",    "test"  },
            { "300",   "400",     "500"   },
            { "text",  "600",     ""      },
            { "700",   "800",     "900"   },
            { "",      "",        ""      }
        };

        for (int r = 0; r < 10; r++)
        {
            for (int c = 0; c < 3; c++)
            {
                ws.Cells[r, c].PutValue(testData[r, c]);
            }
        }

        wb.Save(filePath);
    }
}