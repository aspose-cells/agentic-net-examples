using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace ExcelToCsvBatch
{
    class Program
    {
        static void Main(string[] args)
        {
            // Folder containing Excel files
            string sourceFolder = @"C:\InputExcelFiles";
            // Folder where CSV files will be saved
            string targetFolder = @"C:\OutputCsvFiles";

            // Verify source folder exists
            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Source folder not found: {sourceFolder}");
                return;
            }

            // Ensure target folder exists
            if (!Directory.Exists(targetFolder))
                Directory.CreateDirectory(targetFolder);

            // Get all Excel files (xls, xlsx, xlsm) in the source folder
            string[] excelFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
            var supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm" };
            var filesToConvert = new List<string>();

            foreach (var file in excelFiles)
            {
                if (Array.Exists(supportedExtensions, ext => ext.Equals(Path.GetExtension(file), StringComparison.OrdinalIgnoreCase)))
                    filesToConvert.Add(file);
            }

            int totalFiles = filesToConvert.Count;
            if (totalFiles == 0)
            {
                Console.WriteLine("No Excel files found to convert.");
                return;
            }

            Console.WriteLine($"Found {totalFiles} Excel file(s). Starting conversion...");

            for (int i = 0; i < totalFiles; i++)
            {
                string excelPath = filesToConvert[i];
                string csvFileName = Path.GetFileNameWithoutExtension(excelPath) + ".csv";
                string csvPath = Path.Combine(targetFolder, csvFileName);

                try
                {
                    // Load the Excel workbook
                    Workbook workbook = new Workbook(excelPath);

                    // Save as CSV
                    workbook.Save(csvPath, SaveFormat.Csv);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error converting '{excelPath}': {ex.Message}");
                    continue;
                }

                // Report progress
                int percent = (int)(((i + 1) / (double)totalFiles) * 100);
                Console.WriteLine($"[{percent}%] Converted: {Path.GetFileName(excelPath)} -> {csvFileName}");
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}