using System;
using System.IO;
using System.Text;
using System.IO.Compression;
using Aspose.Cells;

namespace AsposeCellsCompressionDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: AsposeCellsCompressionDemo <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "output_compressed.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Enumerate each cell in the used range
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only string cells
                            if (cell.Type == CellValueType.IsString)
                            {
                                string originalText = cell.StringValue;

                                // Convert the string to UTF‑8 byte array
                                byte[] utf8Bytes = Encoding.UTF8.GetBytes(originalText);

                                // Compress the UTF‑8 bytes using GZip
                                byte[] compressedBytes = CompressBytes(utf8Bytes);

                                // Store the compressed data back into the cell as a Base64 string
                                // (Base64 keeps the data printable and Excel‑compatible)
                                string base64Compressed = Convert.ToBase64String(compressedBytes);
                                cell.PutValue(base64Compressed);
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Compresses a byte array using GZip.
        /// </summary>
        /// <param name="data">The raw byte array to compress.</param>
        /// <returns>The compressed byte array.</returns>
        private static byte[] CompressBytes(byte[] data)
        {
            if (data == null || data.Length == 0)
                return data;

            using (MemoryStream output = new MemoryStream())
            {
                using (GZipStream gzip = new GZipStream(output, CompressionMode.Compress, leaveOpen: true))
                {
                    gzip.Write(data, 0, data.Length);
                }
                // Reset position to read the compressed data
                output.Position = 0;
                return output.ToArray();
            }
        }
    }
}