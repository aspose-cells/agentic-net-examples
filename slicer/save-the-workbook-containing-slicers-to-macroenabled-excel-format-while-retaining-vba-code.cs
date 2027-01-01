// Title: Convert an Excel workbook with slicers to a macro‑enabled XLSM file while preserving VBA code using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# save workbook containing slicers as macro‑enabled XLSM preserving VBA | How to keep slicers and VBA macros when converting Excel file to .xlsm with Aspose.Cells | C# example for exporting Excel workbook with slicers and VBA project to XLSM using Aspose.Cells | Saving Excel workbook with slicers to macro‑enabled format without losing VBA code | Aspose.Cells .NET load workbook with slicers and export to XLSM while retaining macros
// Tags: save workbook as xlsm Aspose.Cells | preserve slicers during XLSM export | retain VBA project when saving Excel with Aspose | macro‑enabled Excel file generation C# | Aspose.Cells slicer support in macro‑enabled workbooks

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace SaveWorkbookWithSlicersAndVba
{
    // The sample program validates input arguments, loads an Excel workbook that may contain slicers, tables, and charts using Aspose.Cells, checks for an embedded VBA project, and then saves the workbook as a macro‑enabled XLSM file, ensuring that both slicers and any VBA code are retained.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: SaveWorkbookWithSlicersAndVba <inputWorkbookPath> [outputWorkbookPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    // Replace existing extension with .xlsm or add .xlsm if none
                    string directory = Path.GetDirectoryName(inputPath);
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                    outputPath = Path.Combine(directory, fileNameWithoutExt + ".xlsm");
                }

                // Load the workbook (it may contain slicers, tables, charts, etc.)
                Workbook workbook = new Workbook(inputPath);

                // Check for VBA project presence
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Warning: No VBA project detected in the source workbook.");
                }
                else
                {
                    Console.WriteLine($"VBA project found. Modules count: {vbaProject.Modules.Count}");
                }

                // Save as macro‑enabled workbook (XLSM) which preserves slicers and VBA code
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" as macro‑enabled format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
