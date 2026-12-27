using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace DateToJapaneseEraPdfConverter
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Input directory containing .xls files.
        /// 2. Output directory where PDF files will be written.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: DateToJapaneseEraPdfConverter <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder: {outputFolder}. {ex.Message}");
                    return;
                }
            }

            string[] xlsFiles = Directory.GetFiles(inputFolder, "*.xls", SearchOption.TopDirectoryOnly);
            if (xlsFiles.Length == 0)
            {
                Console.WriteLine($"No .xls files found in {inputFolder}");
                return;
            }

            foreach (string xlsPath in xlsFiles)
            {
                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(xlsPath)}");
                    Workbook workbook = new Workbook(xlsPath);

                    // Apply Japanese era format to all date cells
                    ApplyJapaneseEraFormat(workbook);

                    // Prepare PDF output path
                    string pdfFileName = Path.GetFileNameWithoutExtension(xlsPath) + ".pdf";
                    string pdfPath = Path.Combine(outputFolder, pdfFileName);

                    // Save as PDF with default options (you can customize PdfSaveOptions if needed)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions();
                    // Example of setting a security option (optional)
                    //PdfSecurityOptions sec = new PdfSecurityOptions
                    //{
                    //    OwnerPassword = "owner",
                    //    UserPassword = "user",
                    //    PrintPermission = true
                    //};
                    //pdfOptions.SecurityOptions = sec;

                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Saved PDF: {pdfFileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process {Path.GetFileName(xlsPath)}: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        /// <summary>
        /// Scans all worksheets and cells in the workbook.
        /// For each cell that contains a DateTime value, applies a style
        /// with a custom number format that displays the date in Japanese era.
        /// </summary>
        /// <param name="workbook">The workbook to modify.</param>
        private static void ApplyJapaneseEraFormat(Workbook workbook)
        {
            // Japanese era custom format string.
            // The format uses the locale identifier for Japanese (ja-JP) and the era specifier "ggge".
            // Example result: "令和3年5月1日"
            const string japaneseEraFormat = "[$-ja-JP]ggge\"年\"m\"月\"d\"日\"";

            // Create a style once and reuse it.
            Style eraStyle = workbook.CreateStyle();
            eraStyle.Custom = japaneseEraFormat;

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Determine the used range to limit iteration.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsDateTime)
                        {
                            // Apply the Japanese era style.
                            cell.SetStyle(eraStyle);
                        }
                    }
                }
            }
        }
    }
}