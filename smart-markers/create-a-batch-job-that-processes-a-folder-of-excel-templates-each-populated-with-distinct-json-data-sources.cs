// Title: C# batch job to populate Excel templates with JSON data using Aspose.Cells smart markers
// Common Searches: C# console app to fill Excel templates from matching JSON files using Aspose.Cells | How to use WorkbookDesigner to process a folder of .xlsx templates with JSON data | Batch generate Excel workbooks with smart markers from JSON sources in C# | Aspose.Cells example for iterating over templates and applying JSON smart markers | Run a batch job that reads JSON files and populates corresponding Excel templates with Aspose.Cells
// Tags: WorkbookDesigner JSON data source integration | automated smart marker replacement for .xlsx files | Aspose.Cells console batch job for template population | loading Aspose.Cells license in C# application | directory-based Excel generation using smart markers

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace BatchExcelJsonProcessor
{
    // A C# console program that scans an input folder for Excel (.xlsx/.xls) templates, matches each template with a JSON file of the same base name, loads an optional Aspose.Cells license, uses WorkbookDesigner to set a JSON data source named "DataSource", processes all smart markers, and saves the populated workbook to an output folder. The utility handles missing files, creates the output directory if needed, and logs progress and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputFolder;
            string outputFolder;

            if (args.Length >= 2)
            {
                inputFolder = args[0];
                outputFolder = args[1];
            }
            else
            {
                // Default folders relative to the executable location
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                inputFolder = Path.Combine(baseDir, "Templates");
                outputFolder = Path.Combine(baseDir, "Output");
                Console.WriteLine("Usage: BatchExcelJsonProcessor <InputFolder> <OutputFolder>");
                Console.WriteLine($"No arguments supplied. Using defaults:");
                Console.WriteLine($"  InputFolder : {inputFolder}");
                Console.WriteLine($"  OutputFolder: {outputFolder}");
            }

            // Validate input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Optional: Load Aspose.Cells license if a license file is present
            LoadLicenseIfExists();

            // Gather all Excel template files (support .xlsx and .xls)
            string[] templateFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            List<string> excelTemplates = new List<string>();
            foreach (var file in templateFiles)
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext == ".xlsx" || ext == ".xls")
                {
                    excelTemplates.Add(file);
                }
            }

            if (excelTemplates.Count == 0)
            {
                Console.WriteLine("No Excel template files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {excelTemplates.Count} template(s). Starting processing...");

            foreach (var templatePath in excelTemplates)
            {
                string baseName = Path.GetFileNameWithoutExtension(templatePath);
                string jsonPath = Path.Combine(inputFolder, baseName + ".json");
                string outputPath = Path.Combine(outputFolder, baseName + "_Processed.xlsx");

                if (!File.Exists(jsonPath))
                {
                    Console.Error.WriteLine($"Warning: JSON data file not found for template '{baseName}'. Expected at: {jsonPath}. Skipping this template.");
                    continue;
                }

                try
                {
                    ProcessTemplate(templatePath, jsonPath, outputPath);
                    Console.WriteLine($"Successfully processed '{baseName}'. Output saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error processing template '{baseName}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        private static void LoadLicenseIfExists()
        {
            string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");
            if (File.Exists(licensePath))
            {
                try
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license loaded successfully.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to load Aspose.Cells license: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Processes a single Excel template by injecting JSON data via WorkbookDesigner.
        /// </summary>
        /// <param name="templatePath">Full path to the Excel template file.</param>
        /// <param name="jsonPath">Full path to the JSON data file.</param>
        /// <param name="outputPath">Full path where the processed workbook will be saved.</param>
        private static void ProcessTemplate(string templatePath, string jsonPath, string outputPath)
        {
            // Load the workbook template
            Workbook workbook = new Workbook(templatePath);

            // Read JSON content
            string jsonData = File.ReadAllText(jsonPath);

            // Initialize WorkbookDesigner with the loaded workbook
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // Use a generic data source name; smart markers in the template should reference this name.
            // Example marker in the template: &=$DataSource.PropertyName
            const string jsonDataSourceName = "DataSource";

            // Set the JSON data source
            designer.SetJsonDataSource(jsonDataSourceName, jsonData);

            // Process all smart markers in the workbook
            designer.Process();

            // Save the processed workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
        }
    }
}
