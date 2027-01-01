// Title: How to insert images into Excel with Aspose.Cells C# using an &Image smart marker bound to file paths
// Common Searches: C# Aspose.Cells insert image smart marker from file path list | embed pictures in Excel worksheet using &Image=Photo marker Aspose.Cells | WorkbookDesigner bind list of image file paths for smart markers C# | set row height and column width for image smart markers in Aspose.Cells
// Tags: image smart marker with WorkbookDesigner | bind image file paths to Aspose.Cells data source | embed pictures into XLSX using Aspose.Cells C# | adjust row height for Excel image markers | process &Image marker in C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace InsertImageSmartMarkerDemo
{
    // Simple data class that holds the image file path.
    // The example creates an in‑memory workbook, places the smart marker "&Image=Photo" in cell A1, adjusts row height and column width, builds a List<Person> where each Person stores a full image file path, binds this list to the WorkbookDesigner as the "People" data source, processes the smart markers, and saves the result to ImageSmartMarkerResult.xlsx while handling missing files and save errors.
    public class Person
    {
        // The property name used in the smart marker.
        public string Photo { get; set; }

        public Person(string photoPath)
        {
            Photo = photoPath;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the template workbook with an image smart marker.
                // -----------------------------------------------------------------
                // Create a new workbook (in-memory) and get the first worksheet.
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];

                // Place the image smart marker in cell A1.
                // The syntax "&Image=Photo" tells Aspose.Cells to replace the marker
                // with an image whose file path is supplied by the "Photo" field of the data source.
                sheet.Cells["A1"].PutValue("&Image=Photo");

                // Optionally, set the row height and column width so the image is visible.
                sheet.Cells.SetRowHeight(0, 120);      // Row 1 height
                sheet.Cells.SetColumnWidth(0, 30);    // Column A width

                // -----------------------------------------------------------------
                // 2. Prepare the data source (list of Person objects with image paths).
                // -----------------------------------------------------------------
                // Define the image files you want to embed. Adjust the paths as needed.
                // The program will verify that each file exists before processing.
                string[] imageFiles = new string[]
                {
                    "image1.jpg",
                    "image2.png"
                };

                List<Person> people = new List<Person>();
                foreach (string imgPath in imageFiles)
                {
                    if (!File.Exists(imgPath))
                    {
                        Console.WriteLine($"Warning: Image file not found: {imgPath}");
                        continue; // Skip missing files.
                    }

                    people.Add(new Person(Path.GetFullPath(imgPath)));
                }

                if (people.Count == 0)
                {
                    Console.WriteLine("No valid image files were found. Exiting.");
                    return;
                }

                // -----------------------------------------------------------------
                // 3. Use WorkbookDesigner to bind the data source and process the smart marker.
                // -----------------------------------------------------------------
                // Initialize the designer with the template workbook.
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

                // Bind the list to a data source name (any name you like, here "People").
                designer.SetDataSource("People", people);

                // Process the smart markers.
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the resulting workbook.
                // -----------------------------------------------------------------
                string outputPath = "ImageSmartMarkerResult.xlsx";
                try
                {
                    designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
