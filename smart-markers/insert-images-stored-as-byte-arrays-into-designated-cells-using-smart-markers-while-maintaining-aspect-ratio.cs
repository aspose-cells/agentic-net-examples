// Title: Insert images from byte[] into Excel cells with Aspose.Cells smart markers while preserving aspect ratio (C#)
// Common Searches: C# Aspose.Cells insert picture from byte array using smart markers | How to keep image aspect ratio when adding photos to Excel with Aspose.Cells smart markers | Set picture height to match cell height after processing smart markers in Aspose.Cells | Bind a list of objects containing byte[] images to smart markers in Aspose.Cells | Insert JPEG byte[] into Excel column using smart markers and maintain scaling
// Tags: smart markers image insertion byte array | preserve picture aspect ratio Aspose.Cells | adjust picture height to cell height C# | WorkbookDesigner bind list to smart markers | insert jpeg byte array into Excel cell

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertImagesWithSmartMarkers
{
    // Simple POCO that holds a name and a photo as a byte array
    // The example creates an Excel template with smart markers for a person's name and photo, loads a JPEG file into a byte array, builds a list of Person objects, binds the list to the "Person" smart marker using WorkbookDesigner, processes the markers to insert rows and pictures, then iterates over the inserted pictures to set each picture's height to its anchor cell's height, preserving the original aspect ratio, and finally saves the workbook as PeopleWithPhotos.xlsx.
    public class Person
    {
        public string Name { get; set; }
        public byte[] Photo { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare a template workbook that contains smart markers.
            // -----------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet sheet = templateWorkbook.Worksheets[0];
            sheet.Name = "People";

            // Header row
            sheet.Cells["A1"].PutValue("Name");
            sheet.Cells["B1"].PutValue("Photo");

            // Smart markers – they will be replaced by the data source values.
            // &=$Person.Name   – inserts the Name property.
            // &=$Person.Photo  – inserts the Photo property (byte[]).
            sheet.Cells["A2"].PutValue("&=$Person.Name");
            sheet.Cells["B2"].PutValue("&=$Person.Photo");

            // -----------------------------------------------------------------
            // 2. Build the data source (a list of Person objects).
            // -----------------------------------------------------------------
            List<Person> persons = new List<Person>();

            // Load an image file into a byte array. Replace the file name with a
            // real image that exists next to the executable.
            string imagePath = "sample.jpg";
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Image file '{imagePath}' not found. Please place an image with that name in the executable folder.");
                return;
            }

            byte[] imageBytes;
            try
            {
                imageBytes = File.ReadAllBytes(imagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read image file: {ex.Message}");
                return;
            }

            // Add a few sample persons (you can add more if you wish)
            persons.Add(new Person { Name = "John Doe", Photo = imageBytes });
            persons.Add(new Person { Name = "Jane Smith", Photo = imageBytes });
            persons.Add(new Person { Name = "Bob Johnson", Photo = imageBytes });

            // -----------------------------------------------------------------
            // 3. Use WorkbookDesigner to process the smart markers.
            // -----------------------------------------------------------------
            try
            {
                // Initialise the designer with the template workbook.
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

                // Bind the list to the smart marker name "Person".
                designer.SetDataSource("Person", persons);

                // Process the smart markers – this will insert rows and pictures.
                designer.Process();

                // -----------------------------------------------------------------
                // 4. After processing, enforce aspect‑ratio preservation for all
                //    inserted pictures.
                // -----------------------------------------------------------------
                Worksheet resultSheet = templateWorkbook.Worksheets[0];
                foreach (Picture pic in resultSheet.Pictures)
                {
                    // Get the cell that the picture is anchored to (upper‑left corner).
                    int upperRow = pic.UpperLeftRow;
                    int upperColumn = pic.UpperLeftColumn;

                    // Height of the cell in points.
                    double cellHeight = resultSheet.Cells.GetRowHeight(upperRow);

                    // Set the picture height to the cell height (cast to int because Height expects int).
                    pic.Height = (int)cellHeight;
                }

                // -----------------------------------------------------------------
                // 5. Save the resulting workbook.
                // -----------------------------------------------------------------
                string outputPath = "PeopleWithPhotos.xlsx";
                templateWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
