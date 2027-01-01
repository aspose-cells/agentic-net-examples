// Title: Reading the ScaleCrop built‑in document property of an XLSX workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells read ScaleCrop built‑in document property from XLSX | How to get the image scaling flag (ScaleCrop) of an Excel workbook using Aspose.Cells | Aspose.Cells BuiltInDocumentProperties ScaleCrop example in .NET | Query ScaleCrop property of a workbook with Aspose.Cells C# code | Retrieve ScaleCrop flag from existing Excel file using Aspose.Cells API
// Tags: Aspose.Cells retrieve ScaleCrop built‑in flag | BuiltInDocumentPropertyCollection image scaling flag | C# extract workbook ScaleCrop flag | Aspose.Cells workbook property access | XLSX document property handling Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace ScaleCropDemo
{
    // The sample opens an existing XLSX file (or creates one if missing), accesses the BuiltInDocumentPropertyCollection, reads the ScaleCrop flag that indicates image scaling, prints its Boolean value, and shows optional code to toggle and save the flag using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to work with.
            // If a path is supplied as a command‑line argument it will be used,
            // otherwise a default file name "sample.xlsx" in the current directory is used.
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            try
            {
                // If the workbook does not exist, create one, set the ScaleCrop flag,
                // and save it so that we have something to open later.
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook not found at \"{workbookPath}\". Creating a new workbook for demonstration.");

                    Workbook newWb = new Workbook();

                    // Access built‑in document properties and set ScaleCrop.
                    BuiltInDocumentPropertyCollection newProps = newWb.BuiltInDocumentProperties;
                    newProps.ScaleCrop = true; // set to true for demonstration

                    // Save the workbook.
                    newWb.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created workbook \"{workbookPath}\" with ScaleCrop set to true.");
                }

                // Open the existing workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the built‑in document properties collection.
                BuiltInDocumentPropertyCollection properties = workbook.BuiltInDocumentProperties;

                // Query the ScaleCrop property.
                bool scaleCropFlag = properties.ScaleCrop;

                // Output the result.
                Console.WriteLine($"ScaleCrop property value for \"{workbookPath}\": {scaleCropFlag}");

                // (Optional) Demonstrate changing the flag and saving.
                // Uncomment the following lines if you wish to toggle the flag.
                /*
                properties.ScaleCrop = !scaleCropFlag;
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"ScaleCrop property toggled to: {properties.ScaleCrop}");
                */
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
