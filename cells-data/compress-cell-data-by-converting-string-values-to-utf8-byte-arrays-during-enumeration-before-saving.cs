// Title: Compress string cell values to GZip‑encoded Base64 and replace them in an XLSX workbook using Aspose.Cells for .NET
// Common Searches: how to gzip compress string values in Excel cells with Aspose.Cells C# | replace Excel cell text with Base64 compressed data using Aspose.Cells | enumerate used range and compress cell strings in a .xlsx file in C# | save compressed string cells back to workbook with Aspose.Cells | decompress Base64 GZip string from an Aspose.Cells cell in C#
// Tags: gzip compression of Excel cell strings Aspose.Cells | store compressed base64 string in worksheet cell C# | iterate worksheet used range Aspose.Cells | utf8 byte array compression for Excel data | extract original text from compressed cell Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.IO.Compression;
using Aspose.Cells;

namespace AsposeCellsCompressionDemo
{
    // The example loads an XLSX file with Aspose.Cells, iterates each worksheet's used range, compresses non‑empty string cells by converting them to UTF‑8 bytes, GZip‑compressing, and encoding the result as Base64, then writes the compressed string back to the cell, saves the workbook, and demonstrates how to decompress a compressed cell value.
    class Program
    {
        /// <param name="input">The original string value.</param>
        /// <returns>Base64 representation of the compressed UTF‑8 byte array.</returns>
        private static string CompressString(string input)
        {
            if (input == null)
                return null;

            byte[] utf8Bytes = Encoding.UTF8.GetBytes(input);
            using (var outputStream = new MemoryStream())
            {
                using (var gzip = new GZipStream(outputStream, CompressionLevel.Optimal, leaveOpen: true))
                {
                    gzip.Write(utf8Bytes, 0, utf8Bytes.Length);
                }
                // After closing GZipStream, the compressed data is in outputStream
                byte[] compressedBytes = outputStream.ToArray();
                return Convert.ToBase64String(compressedBytes);
            }
        }

        /// <summary>
        /// Decompresses a Base64 encoded GZip string back to its original UTF‑8 string.
        /// </summary>
        /// <param name="base64Compressed">Base64 string containing compressed data.</param>
        /// <returns>The original uncompressed string.</returns>
        private static string DecompressString(string base64Compressed)
        {
            if (base64Compressed == null)
                return null;

            byte[] compressedBytes = Convert.FromBase64String(base64Compressed);
            using (var inputStream = new MemoryStream(compressedBytes))
            using (var gzip = new GZipStream(inputStream, CompressionMode.Decompress))
            using (var outputStream = new MemoryStream())
            {
                gzip.CopyTo(outputStream);
                byte[] utf8Bytes = outputStream.ToArray();
                return Encoding.UTF8.GetString(utf8Bytes);
            }
        }

        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "compressed_output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\" with used range rows 0-{maxRow}, columns 0-{maxCol}.");

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Process only string cells
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;
                                if (!string.IsNullOrEmpty(original))
                                {
                                    string compressed = CompressString(original);
                                    // Replace the cell value with the compressed Base64 string
                                    cell.PutValue(compressed);

                                    // Optional: Log size reduction information
                                    int originalBytes = Encoding.UTF8.GetByteCount(original);
                                    int compressedBytes = Convert.FromBase64String(compressed).Length;
                                    Console.WriteLine($"Cell {cell.Name}: {originalBytes} bytes -> {compressedBytes} bytes (compressed)");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Compressed workbook saved as \"{outputPath}\".");

                // Demonstrate decompression of a sample cell (first string cell found)
                DemonstrateDecompression(workbook);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Finds the first cell that contains a compressed Base64 string, decompresses it,
        /// and writes the original value to the console for verification.
        /// </summary>
        /// <param name="workbook">The workbook that has been processed.</param>
        private static void DemonstrateDecompression(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString)
                        {
                            string compressedBase64 = cell.StringValue;
                            try
                            {
                                string decompressed = DecompressString(compressedBase64);
                                Console.WriteLine($"Decompressed value from cell {cell.Name}: \"{decompressed}\"");
                                return; // demonstration complete
                            }
                            catch
                            {
                                // Not a valid compressed Base64 string – continue searching
                            }
                        }
                    }
                }
            }

            Console.WriteLine("No compressed string cell found for decompression demonstration.");
        }
    }
}
