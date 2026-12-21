// Title: Read a CSV with mixed UTF-8 and UTF-16LE encoding using TxtLoadOptions.IsMultiEncoded in Aspose.Cells for .NET and verify Unicode characters
// Common Searches: Aspose.Cells C# load CSV containing both UTF-8 and UTF-16LE sections | Enable TxtLoadOptions.IsMultiEncoded to read mixed‑encoding CSV files | Validate Cyrillic and Chinese characters after importing CSV with Aspose.Cells | How to preserve Unicode characters when converting mixed‑encoding CSV to Excel using Aspose.Cells | Example of detecting multiple encodings in a CSV with Aspose.Cells TxtLoadOptions
// Tags: TxtLoadOptions multi‑encoding CSV | Aspose.Cells mixed encoding support | Unicode preservation CSV to Excel | C# load CSV with UTF‑8 and UTF‑16LE | Workbook verification of Unicode cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsMixedEncodingDemo
{
    // The example creates a temporary CSV that mixes UTF-8 and UTF-16LE encoded rows, configures TxtLoadOptions.IsMultiEncoded to detect the different encodings, loads the file into an Aspose.Cells Workbook, checks that Cyrillic and Chinese characters are retained in the cells, saves the workbook as XLSX for manual inspection, and cleans up the temporary file.
    class Program
    {
        static void Main()
        {
            // Path for the temporary mixed‑encoding CSV file
            string tempCsvPath = Path.Combine(Path.GetTempPath(), "mixed_encoding_demo.csv");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a CSV file that contains sections encoded with
                //    different character sets (UTF‑8 and UTF‑16LE).
                // ------------------------------------------------------------
                using (FileStream fs = new FileStream(tempCsvPath, FileMode.Create, FileAccess.Write))
                {
                    // ----- UTF‑8 encoded part (default, no BOM) -----
                    string utf8Part = "ID,Name,Comment\n" +          // header
                                      "1,John,Hello\n";           // simple ASCII row
                    byte[] utf8Bytes = Encoding.UTF8.GetBytes(utf8Part);
                    fs.Write(utf8Bytes, 0, utf8Bytes.Length);

                    // ----- UTF‑16LE encoded part (with BOM) -----
                    // This part contains Cyrillic and Chinese characters.
                    string utf16Part = "2,Мария,Привет\n" +          // Cyrillic row
                                       "3,张三,你好\n";            // Chinese row
                    // Write UTF‑16LE BOM (0xFF,0xFE)
                    byte[] bom = Encoding.Unicode.GetPreamble();
                    fs.Write(bom, 0, bom.Length);

                    byte[] utf16Bytes = Encoding.Unicode.GetBytes(utf16Part);
                    fs.Write(utf16Bytes, 0, utf16Bytes.Length);
                }

                // ------------------------------------------------------------
                // 2. Configure TxtLoadOptions to handle multiple encodings.
                // ------------------------------------------------------------
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    IsMultiEncoded = true,   // Enable detection of mixed encodings
                    Separator = ',',         // Standard CSV separator
                    HasTextQualifier = false // No text qualifier needed for this demo
                };

                // ------------------------------------------------------------
                // 3. Load the CSV file into a Workbook using the options above.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(tempCsvPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 4. Verify that Unicode characters are preserved.
                // ------------------------------------------------------------
                // Expected values for the rows that were written in UTF‑16LE.
                var expectedValues = new (string Address, string Expected)[]
                {
                    ("A3", "2"),
                    ("B3", "Мария"),
                    ("C3", "Привет"),
                    ("A4", "3"),
                    ("B4", "张三"),
                    ("C4", "你好")
                };

                bool allMatch = true;
                Console.WriteLine("Verifying loaded cell values:");
                foreach (var (address, expected) in expectedValues)
                {
                    string actual = cells[address].StringValue;
                    bool match = string.Equals(actual, expected, StringComparison.Ordinal);
                    Console.WriteLine($"{address}: Expected=\"{expected}\", Actual=\"{actual}\" => {(match ? "OK" : "MISMATCH")}");
                    if (!match) allMatch = false;
                }

                // ------------------------------------------------------------
                // 5. Report the overall result.
                // ------------------------------------------------------------
                if (allMatch)
                {
                    Console.WriteLine("\nAll Unicode characters were loaded correctly.");
                }
                else
                {
                    Console.WriteLine("\nOne or more Unicode characters were not loaded as expected.");
                }

                // Optional: Save the workbook to an XLSX file to inspect manually.
                string outputXlsx = Path.Combine(Path.GetDirectoryName(tempCsvPath) ?? ".", "MixedEncodingResult.xlsx");
                workbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputXlsx}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary CSV file.
                if (File.Exists(tempCsvPath))
                {
                    try
                    {
                        File.Delete(tempCsvPath);
                    }
                    catch
                    {
                        // If deletion fails, ignore – the file is in the temp folder.
                    }
                }
            }
        }
    }
}
