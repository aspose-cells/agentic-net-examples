// Title: Load a UTF‑16 encoded CSV with Chinese, Japanese, and Korean characters using TxtLoadOptions in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load CSV file encoded in UTF-16 with Asian characters | How to set Encoding.Unicode in TxtLoadOptions for CSV import in .NET | Reading a UTF-16 CSV containing Chinese, Japanese, Korean text with Aspose.Cells | Specify separator and text qualifier when loading Unicode CSV using Aspose.Cells | Convert UTF-16 CSV to XLSX in C# with Aspose.Cells TxtLoadOptions
// Tags: TxtLoadOptions CSV UTF-16 import | Aspose.Cells load Unicode CSV | C# convert UTF-16 CSV to XLSX | CSV separator and text qualifier Aspose.Cells | Asian characters CSV Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace TxtLoadOptionsUtf16Demo
{
    // The example writes a CSV file encoded in UTF-16 that contains Chinese, Japanese, and Korean text, configures TxtLoadOptions with Encoding.Unicode, a comma separator, and text‑qualifier handling, loads the CSV into an Aspose.Cells Workbook, prints the cell values, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            string csvPath = "AsianCharacters.csv";
            string outputXlsxPath = "AsianCharacters_Output.xlsx";

            // Sample CSV content with Asian characters (Chinese, Japanese, Korean)
            // The file will be saved using UTF-16 (Unicode) encoding.
            string csvContent = "\"姓名\",\"城市\",\"备注\"\n" +
                                "\"张伟\",\"北京\",\"测试中文字符\"\n" +
                                "\"山田太郎\",\"東京\",\"テスト日本語文字\"\n" +
                                "\"김민수\",\"서울\",\"테스트 한국어 문자\"";

            try
            {
                // Write the CSV file with UTF-16 encoding (Encoding.Unicode)
                File.WriteAllText(csvPath, csvContent, Encoding.Unicode);
                Console.WriteLine($"CSV file written to '{Path.GetFullPath(csvPath)}' using UTF-16 encoding.");

                // Configure TxtLoadOptions for CSV loading
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',               // CSV separator
                    SeparatorString = ",",
                    HasTextQualifier = true,       // Enable handling of quoted text
                    TextQualifier = '\"',
                    Encoding = Encoding.Unicode    // Specify UTF-16 encoding
                };

                // Load the CSV file into a Workbook using the specified options
                Workbook workbook = new Workbook(csvPath, loadOptions);
                Console.WriteLine("CSV file loaded successfully into a Workbook.");

                // Access the first worksheet and display its content
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                Console.WriteLine("\nLoaded cell values:");
                for (int row = 0; row <= cells.MaxDataRow; row++)
                {
                    for (int col = 0; col <= cells.MaxDataColumn; col++)
                    {
                        Console.Write(cells[row, col].StringValue);
                        if (col < cells.MaxDataColumn) Console.Write("\t");
                    }
                    Console.WriteLine();
                }

                // Save the workbook to an Excel file
                workbook.Save(outputXlsxPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{Path.GetFullPath(outputXlsxPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup: delete the temporary CSV file if you don't need it afterwards
                // File.Delete(csvPath);
            }
        }
    }
}
