using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCompressionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (can be any supported format, e.g., .xlsx)
            const string inputPath = "input.xlsx";

            // Load the workbook – if the file does not exist, create a simple workbook instead
            Workbook workbook;
            try
            {
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook in memory.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";
                    ws.Cells["A1"].PutValue("Hello");
                    ws.Cells["B1"].PutValue("World");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Configure XlsbSaveOptions with OoxmlCompressionType Level3
            XlsbSaveOptions saveOptions = new XlsbSaveOptions
            {
                CompressionType = OoxmlCompressionType.Level3
            };

            // Prepare a memory stream to receive the compressed file
            using (MemoryStream compressedStream = new MemoryStream())
            {
                try
                {
                    Console.WriteLine("Saving workbook to memory stream with compression level 3...");
                    // Save the workbook to the stream using the configured options
                    workbook.Save(compressedStream, saveOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during save operation: {ex.Message}");
                    return;
                }

                // Reset stream position for any subsequent read/write operations
                compressedStream.Position = 0;

                // Optionally write the stream to a physical file to verify the result
                const string outputPath = "compressed_output.xlsb";
                try
                {
                    using (FileStream fileOut = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                    {
                        compressedStream.CopyTo(fileOut);
                    }
                    Console.WriteLine($"Compressed workbook written to \"{outputPath}\" ({compressedStream.Length} bytes).");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing compressed file to disk: {ex.Message}");
                }
            }

            // Clean up
            workbook.Dispose();
            Console.WriteLine("Operation completed.");
        }
    }
}