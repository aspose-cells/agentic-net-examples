using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace DocumentPropertyCountDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine workbook source
                Workbook workbook;
                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    Console.WriteLine($"Loading workbook from \"{args[0]}\"...");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a new workbook in memory.");
                    workbook = new Workbook();
                }

                // Retrieve built‑in document properties collection
                DocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;
                int builtInCount = builtInProps.Count;
                Console.WriteLine($"Built‑in document properties count: {builtInCount}");

                // Retrieve custom document properties collection
                DocumentPropertyCollection customProps = workbook.CustomDocumentProperties;
                int customCount = customProps.Count;
                Console.WriteLine($"Custom document properties count: {customCount}");

                // Total count (both collections)
                int totalCount = builtInCount + customCount;
                Console.WriteLine($"Total document properties count: {totalCount}");

                // Optional: demonstrate adding a custom property and recounting
                if (customCount == 0)
                {
                    Console.WriteLine("Adding a sample custom property to illustrate count change...");
                    workbook.CustomDocumentProperties.Add("SampleProperty", "SampleValue");
                    Console.WriteLine($"New custom properties count: {workbook.CustomDocumentProperties.Count}");
                    Console.WriteLine($"Updated total properties count: {workbook.BuiltInDocumentProperties.Count + workbook.CustomDocumentProperties.Count}");
                }

                // Save the workbook (optional) to verify that properties persist
                string outputPath = "DocumentPropertyCountDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}