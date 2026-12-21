// Title: Convert an Excel workbook with slicers to PDF while preserving slicer formatting using Aspose.Cells for .NET
// Common Searches: how to keep slicer formatting when exporting Excel to PDF with Aspose.Cells C# | Aspose.Cells PDF export preserve slicer layout .NET | render Excel slicers as vector graphics in PDF using Aspose.Cells | convert workbook containing slicers to PDF without losing visual appearance Aspose.Cells | set vector rendering for slicers in Aspose.Cells PDF conversion
// Tags: PdfSaveOptions SlicerRenderingMode vector | Excel slicer to PDF conversion Aspose.Cells | preserve slicer appearance PDF export .NET | OnePagePerSheet false layout Aspose.Cells | reflection set PdfSaveOptions property C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, checks for slicers, configures PdfSaveOptions to retain the original worksheet layout (OnePagePerSheet = false) and, when available, sets the SlicerRenderingMode to Vector via reflection to keep slicer visuals, then saves the workbook as a PDF.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are supplied, use them; otherwise fall back to default names.
        string inputPath;
        string outputPath;

        if (args.Length >= 2)
        {
            inputPath = args[0];
            outputPath = args[1];
        }
        else
        {
            inputPath = "SampleWithSlicers.xlsx";
            outputPath = "SampleWithSlicers.pdf";
        }

        // Verify that the input workbook exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found -> {inputPath}");
            return;
        }

        try
        {
            // Load the workbook that contains slicers.
            Workbook workbook = new Workbook(inputPath);

            // Check whether any worksheet actually contains slicers.
            bool slicerFound = false;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws.Slicers.Count > 0)
                {
                    slicerFound = true;
                    break;
                }
            }

            if (!slicerFound)
            {
                Console.WriteLine("Warning: No slicers detected in the workbook. The PDF will be generated without slicer visuals.");
            }

            // Configure PDF save options to preserve slicer visual properties and layout.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Keep the original worksheet layout (do not force one page per sheet).
                OnePagePerSheet = false,

                // Example compliance setting – can be changed as required.
                Compliance = PdfCompliance.PdfA1b
            };

            // Preserve slicer appearance. The SlicerRenderingMode property (available in recent versions)
            // controls how slicers are rendered. Vector rendering keeps the exact style and layout.
            // If the property does not exist in the referenced version, the code will continue without it.
            var slicerModeProp = typeof(PdfSaveOptions).GetProperty("SlicerRenderingMode");
            if (slicerModeProp != null && slicerModeProp.CanWrite)
            {
                // The enum type is Aspose.Cells.Rendering.SlicerRenderingMode.
                Type enumType = slicerModeProp.PropertyType;
                object vectorValue = Enum.Parse(enumType, "Vector");
                slicerModeProp.SetValue(pdfOptions, vectorValue);
                Console.WriteLine("PdfSaveOptions.SlicerRenderingMode set to Vector to retain slicer visuals.");
            }
            else
            {
                Console.WriteLine("PdfSaveOptions.SlicerRenderingMode property not found – default rendering will be used.");
            }

            // Save the workbook as PDF using the configured options.
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Success: Workbook rendered to PDF -> {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during PDF conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
