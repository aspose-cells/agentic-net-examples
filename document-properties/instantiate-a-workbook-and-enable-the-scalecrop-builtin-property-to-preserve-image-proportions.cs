// Title: How to enable the ScaleCrop built‑in document property in Aspose.Cells (C#) to keep image proportions
// Common Searches: Aspose.Cells C# set ScaleCrop property to true for workbook thumbnails | preserve image aspect ratio in Excel files using Aspose.Cells built‑in properties | enable ScaleCrop built‑in document property before saving workbook with Aspose.Cells | C# example for configuring ScaleCrop in Aspose.Cells workbook | how to keep image proportions when generating Excel thumbnails with Aspose.Cells
// Tags: ScaleCrop property Aspose.Cells C# | built‑in document properties workbook | preserve image aspect ratio Excel thumbnail | set workbook property before save Aspose.Cells | enable ScaleCrop for Xlsx output

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace ScaleCropDemo
{
    // The example creates a new Workbook, accesses its BuiltInDocumentPropertyCollection, sets the ScaleCrop property to true so that generated thumbnails retain image proportions, prints the property value for verification, and saves the workbook as ScaleCropEnabled.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the built‑in document properties collection
                BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;

                // Enable ScaleCrop to preserve image proportions when generating thumbnails
                builtInProps.ScaleCrop = true;

                // Output the current value to the console for verification
                Console.WriteLine("ScaleCrop property is set to: " + builtInProps.ScaleCrop);

                // Save the workbook to disk
                string outputPath = "ScaleCropEnabled.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
