// Title: Export numeric values from a specific Excel column to a little‑endian binary file using Aspose.Cells for .NET
// Common Searches: how to export numeric values from an Excel column to a binary file with Aspose.Cells in C# | write double values from column B of an .xlsx to a little‑endian binary using Aspose.Cells | C# code to iterate a worksheet column and save numbers as binary stream | convert Excel column data to little‑endian byte array with Aspose.Cells | command‑line tool for extracting numeric column to binary in .NET
// Tags: export numeric column to binary using Aspose.Cells | little‑endian double serialization in C# | column letter to zero‑based index conversion Aspose.Cells | binarywriter for Excel numeric extraction | command‑line Excel to binary conversion .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ExportNumericColumnToBinary
{
    // The console application validates three arguments (Excel file path, column letter, binary output path), loads the workbook with Aspose.Cells, converts the column letter to a zero‑based index, iterates rows up to the worksheet's MaxDataRow, extracts cells that contain numeric values, converts each double to a little‑endian byte array, and writes the bytes sequentially to the specified binary file using a BinaryWriter.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 3)
                {
                    Console.WriteLine("Usage: ExportNumericColumnToBinary <excelPath> <columnLetter> <binaryOutputPath>");
                    return;
                }

                string excelPath = args[0];
                string columnLetter = args[1].ToUpperInvariant();
                string binaryPath = args[2];

                // Verify the Excel file exists
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at \"{excelPath}\"");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // use the first worksheet
                Cells cells = worksheet.Cells;

                // Convert column letter to zero‑based index (A -> 0, B -> 1, …)
                int columnIndex = ColumnLetterToIndex(columnLetter);
                if (columnIndex < 0)
                {
                    Console.WriteLine($"Error: Invalid column letter \"{columnLetter}\"");
                    return;
                }

                // Prepare the binary output stream
                using (FileStream fs = new FileStream(binaryPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (BinaryWriter writer = new BinaryWriter(fs))
                {
                    // Iterate through rows until we encounter a completely empty cell in the target column
                    int maxRows = cells.MaxDataRow; // last row that contains data in the worksheet
                    for (int row = 0; row <= maxRows; row++)
                    {
                        Cell cell = cells[row, columnIndex];

                        // Skip if the cell is null or not numeric
                        if (cell == null || cell.Type != CellValueType.IsNumeric)
                            continue;

                        double numericValue = cell.DoubleValue;

                        // Convert the double to little‑endian byte array
                        byte[] bytes = BitConverter.GetBytes(numericValue);
                        if (!BitConverter.IsLittleEndian)
                            Array.Reverse(bytes); // ensure little‑endian order on big‑endian platforms

                        // Write the bytes to the binary file
                        writer.Write(bytes);
                    }
                }

                Console.WriteLine($"Successfully exported numeric values from column \"{columnLetter}\" to \"{binaryPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts an Excel column letter (e.g., "A", "AB") to a zero‑based column index.
        /// Returns -1 if the input is not a valid column letter.
        /// </summary>
        private static int ColumnLetterToIndex(string columnLetter)
        {
            if (string.IsNullOrEmpty(columnLetter))
                return -1;

            int index = 0;
            foreach (char c in columnLetter)
            {
                if (c < 'A' || c > 'Z')
                    return -1;

                // Excel columns are base‑26 with no zero digit
                index = index * 26 + (c - 'A' + 1);
            }

            // Convert to zero‑based index
            return index - 1;
        }
    }
}
