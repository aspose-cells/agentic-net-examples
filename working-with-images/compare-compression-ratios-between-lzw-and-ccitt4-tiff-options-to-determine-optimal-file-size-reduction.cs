using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffCompressionComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                string sampleWorkbookPath = "SampleData.xlsx";

                Workbook workbook;
                if (File.Exists(sampleWorkbookPath))
                {
                    workbook = new Workbook(sampleWorkbookPath);
                }
                else
                {
                    // Create a workbook with enough data to make compression noticeable
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Fill 200 rows × 20 columns with random numbers and some text
                    Random rnd = new Random();
                    for (int row = 0; row < 200; row++)
                    {
                        for (int col = 0; col < 20; col++)
                        {
                            if (col % 5 == 0)
                                cells[row, col].PutValue($"Row{row}_Col{col}");
                            else
                                cells[row, col].PutValue(rnd.NextDouble() * 1000);
                        }
                    }

                    // Save the workbook so we have a physical file for reference
                    workbook.Save(sampleWorkbookPath, SaveFormat.Xlsx);
                }

                // -----------------------------------------------------------------
                // 2. Define common image options for TIFF rendering
                // -----------------------------------------------------------------
                ImageOrPrintOptions tiffOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 3. Render with LZW compression
                // -----------------------------------------------------------------
                string lzwOutputPath = "Workbook_LZW.tiff";
                tiffOptions.TiffCompression = TiffCompression.CompressionLZW;

                try
                {
                    WorkbookRender renderLzw = new WorkbookRender(workbook, tiffOptions);
                    renderLzw.ToImage(lzwOutputPath);
                    renderLzw.Dispose();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during LZW rendering: {ex.Message}");
                }

                long lzwSize = new FileInfo(lzwOutputPath).Length;

                // -----------------------------------------------------------------
                // 4. Render with CCITT4 compression
                // -----------------------------------------------------------------
                string ccitt4OutputPath = "Workbook_CCITT4.tiff";
                tiffOptions.TiffCompression = TiffCompression.CompressionCCITT4;

                try
                {
                    WorkbookRender renderCcitt4 = new WorkbookRender(workbook, tiffOptions);
                    renderCcitt4.ToImage(ccitt4OutputPath);
                    renderCcitt4.Dispose();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during CCITT4 rendering: {ex.Message}");
                }

                long ccitt4Size = new FileInfo(ccitt4OutputPath).Length;

                // -----------------------------------------------------------------
                // 5. Report the results
                // -----------------------------------------------------------------
                Console.WriteLine("TIFF Compression Comparison");
                Console.WriteLine("----------------------------");
                Console.WriteLine($"LZW   file: {lzwOutputPath}   Size = {lzwSize:N0} bytes");
                Console.WriteLine($"CCITT4 file: {ccitt4OutputPath} Size = {ccitt4Size:N0} bytes");
                Console.WriteLine();

                if (lzwSize < ccitt4Size)
                {
                    Console.WriteLine("LZW compression yields the smaller file.");
                }
                else if (ccitt4Size < lzwSize)
                {
                    Console.WriteLine("CCITT4 compression yields the smaller file.");
                }
                else
                {
                    Console.WriteLine("Both compressions resulted in files of identical size.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}