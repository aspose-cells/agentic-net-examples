using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToPdf
{
    // Holds information for each file conversion, including custom PDF options.
    public class ConversionTask
    {
        public string InputPath { get; set; } = string.Empty;
        public string OutputPath { get; set; } = string.Empty;
        public PdfSaveOptions PdfOptions { get; set; } = new PdfSaveOptions();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Prepare a list of conversion tasks with per‑file custom options.
            var tasks = new List<ConversionTask>
            {
                new ConversionTask
                {
                    InputPath = @"C:\Input\Report1.xlsx",
                    OutputPath = @"C:\Output\Report1.pdf",
                    PdfOptions = new PdfSaveOptions
                    {
                        // Example: each sheet on a separate page.
                        OnePagePerSheet = false
                    }
                },
                new ConversionTask
                {
                    InputPath = @"C:\Input\Report2.xlsx",
                    OutputPath = @"C:\Output\Report2.pdf",
                    PdfOptions = new PdfSaveOptions
                    {
                        // Example: fit each sheet to a single page.
                        OnePagePerSheet = true
                    }
                }
                // Add more tasks as required.
            };

            // Process each conversion task.
            foreach (var task in tasks)
            {
                try
                {
                    // Verify that the input file exists to avoid FileNotFoundException.
                    if (!File.Exists(task.InputPath))
                    {
                        Console.WriteLine($"Input file not found: {task.InputPath}");
                        continue;
                    }

                    // Load the Excel workbook.
                    var workbook = new Workbook(task.InputPath);

                    // Save the workbook as PDF using the specified options.
                    workbook.Save(task.OutputPath, task.PdfOptions);

                    Console.WriteLine($"Converted '{task.InputPath}' to PDF at '{task.OutputPath}'.");
                }
                catch (Exception ex)
                {
                    // Log any errors that occur during conversion.
                    Console.WriteLine($"Error converting '{task.InputPath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}