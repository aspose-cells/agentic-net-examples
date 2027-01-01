// Title: Export a specific cell range from an Aspose.Cells workbook to a UTF-8 tab-delimited TXT file in C#
// Common Searches: Aspose.Cells C# export selected range to tab delimited text | How to save an Aspose.Cells worksheet as a .txt with tab separators | C# TxtSaveOptions TabDelimited example with UTF-8 encoding | Export only the active sheet to a tab‑delimited file using Aspose.Cells | Set custom export area for TxtSaveOptions in Aspose.Cells .NET
// Tags: Aspose.Cells TabDelimited TxtSaveOptions configuration | C# export selected worksheet range to TXT | Aspose.Cells UTF8 tab delimited output | Export active sheet only Aspose.Cells | Define CellArea for Aspose.Cells export

using System;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsTabDelimitedExport
{
    // The example creates a new Workbook, fills cells A1‑B3 with sample data, defines a CellArea covering that range, configures TxtSaveOptions for TabDelimited format with UTF‑8 encoding and tab separators, and saves the result as "ExportedData.txt" while exporting only the active sheet.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");
                worksheet.Cells["A2"].PutValue("John Doe");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["A3"].PutValue("Jane Smith");
                worksheet.Cells["B3"].PutValue(25);

                // Define the area to export (optional, here we export the filled range)
                CellArea exportArea = new CellArea
                {
                    StartRow = 0,   // Row 0 = A1
                    EndRow = 2,     // Row 2 = A3
                    StartColumn = 0, // Column 0 = A
                    EndColumn = 1    // Column 1 = B
                };

                // Configure TxtSaveOptions for tab‑delimited output
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.TabDelimited)
                {
                    Separator = '\t',
                    SeparatorString = "\t",
                    Encoding = Encoding.UTF8,
                    ExportAllSheets = false,          // Export only the active sheet
                    ExportArea = exportArea,
                    KeepSeparatorsForBlankRow = false,
                    TrimLeadingBlankRowAndColumn = true,
                    TrimTailingBlankCells = false,
                    ExportQuotePrefix = false,
                    AlwaysQuoted = false,
                    QuoteType = TxtValueQuoteType.Normal,
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle
                };

                // Save the workbook as a tab‑delimited text file
                string outputPath = "ExportedData.txt";
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to \"{outputPath}\" as a tab‑delimited TXT file.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
