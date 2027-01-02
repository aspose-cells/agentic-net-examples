using System;
using System.IO;
using Aspose.Cells;

namespace ExportNumericColumnToBinary
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Path to the source Excel file (e.g., data.xlsx)
        ///   2. Column identifier – either a zero‑based index (e.g., 2) or an Excel column letter (e.g., "C")
        ///   3. Path to the output binary file (e.g., numbers.bin)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ExportNumericColumnToBinary <excelFilePath> <column> <outputBinaryPath>");
                Console.WriteLine("   <column> can be a zero‑based index (0 = A) or a column letter (A, B, ...).");
                return;
            }

            string excelPath = args[0];
            string columnArg = args[1];
            string binaryPath = args[2];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // use the first worksheet
                Cells cells = worksheet.Cells;

                // Resolve column index
                int columnIndex = ParseColumnArgument(columnArg);
                if (columnIndex < 0)
                {
                    Console.WriteLine($"Error: Invalid column identifier '{columnArg}'.");
                    return;
                }

                // Determine the last row that contains data in the sheet
                int lastRow = cells.MaxDataRow; // zero‑based index of the last row with data

                using (FileStream fs = new FileStream(binaryPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (BinaryWriter writer = new BinaryWriter(fs))
                {
                    for (int row = 0; row <= lastRow; row++)
                    {
                        Cell cell = cells[row, columnIndex];
                        if (cell == null) continue;

                        // Only process numeric cells
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double numericValue = cell.DoubleValue;

                            // Ensure little‑endian order regardless of platform
                            byte[] bytes = BitConverter.GetBytes(numericValue);
                            if (!BitConverter.IsLittleEndian)
                            {
                                Array.Reverse(bytes);
                            }

                            writer.Write(bytes);
                        }
                    }
                }

                Console.WriteLine($"Successfully exported numeric values from column {columnArg} to binary file '{binaryPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Parses a column argument which may be a letter (e.g., "C") or a zero‑based integer index (e.g., "2").
        /// Returns -1 if the argument cannot be interpreted.
        /// </summary>
        private static int ParseColumnArgument(string arg)
        {
            // Try integer index first
            if (int.TryParse(arg, out int index) && index >= 0)
                return index;

            // Try column letter(s)
            arg = arg.Trim().ToUpperInvariant();
            int result = 0;
            foreach (char ch in arg)
            {
                if (ch < 'A' || ch > 'Z')
                    return -1; // invalid character

                // Excel columns are base‑26 but without a zero digit
                result = result * 26 + (ch - 'A' + 1);
            }

            // Convert to zero‑based index
            return result - 1;
        }
    }
}