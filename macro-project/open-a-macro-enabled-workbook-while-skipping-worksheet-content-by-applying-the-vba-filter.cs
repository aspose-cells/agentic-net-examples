using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the macro‑enabled workbook (XLSM). Adjust as needed.
            string workbookPath = "MacroWorkbook.xlsm";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" was not found.");
                return;
            }

            try
            {
                // Configure load options to load the workbook.
                // Using a generic format (Xlsx) – Aspose.Cells can detect the actual format.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                // Note: LoadDataFilter property is not available in this version of Aspose.Cells.
                // The workbook will be loaded completely; VBA project can still be accessed.

                // Load the workbook with the specified options.
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Output basic information about the VBA project.
                Console.WriteLine($"VBA Project loaded successfully from \"{workbookPath}\".");
                Console.WriteLine($"Number of VBA modules: {vbaProject?.Modules?.Count ?? 0}");

                // Iterate through each module and display its details.
                if (vbaProject != null)
                {
                    foreach (VbaModule module in vbaProject.Modules)
                    {
                        Console.WriteLine("--------------------------------------------------");
                        Console.WriteLine($"Module Name : {module.Name}");
                        Console.WriteLine($"Module Type : {module.Type}");
                        Console.WriteLine("Module Code:");
                        Console.WriteLine(module.Codes ?? "<No code>");
                    }
                }

                // Display worksheet information.
                Console.WriteLine("\nWorksheet information:");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"- Sheet \"{sheet.Name}\" (Index {sheet.Index})");
                }
            }
            catch (Exception ex)
            {
                // Report any exception that occurs during loading or processing.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}