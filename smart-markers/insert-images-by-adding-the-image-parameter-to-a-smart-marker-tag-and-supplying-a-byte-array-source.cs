// Title: Insert pictures into an Excel file using Aspose.Cells smart markers and a byte[] image source in C#
// Common Searches: asp.net insert image into excel with &Image smart marker Aspose.Cells | c# bind byte array to smart marker image field Aspose.Cells | sample code for embedding photos using WorkbookDesigner smart markers | how to use &Image tag to place pictures from byte[] in Excel with Aspose | create excel report with images from database using Aspose.Cells smart markers
// Tags: smart marker image insertion C# | Aspose.Cells byte array image binding | WorkbookDesigner image embedding | Excel export picture from byte array | Aspose.Cells &Image tag usage | C# generate Excel with embedded photos

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace InsertImageSmartMarkerDemo
{
    // Simple data class that contains a name and a photo as a byte array.
    // The example creates a workbook, adds smart markers '&=$Person.Name' and '&Image.Photo?' to cells, converts a Base64‑encoded PNG to a byte array, builds a list of Person objects containing names and photo bytes, sets this list as the 'Person' data source for a WorkbookDesigner, processes the smart markers to replace them with text and embedded images, and saves the result as an XLSX file.
    public class Person
    {
        public string Name { get; set; }
        public byte[] Photo { get; set; }

        public Person(string name, byte[] photo)
        {
            Name = name;
            Photo = photo;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook that will act as the template.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Set a header for clarity.
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Photo");

                // Insert smart markers.
                //   &=$Person.Name   -> inserts the Name value.
                //   &Image.Photo?    -> inserts the image stored in the Photo property (byte[]).
                cells["A2"].PutValue("&=$Person.Name");
                cells["B2"].PutValue("&Image.Photo?");

                // Adjust column widths and row heights so the picture is visible.
                sheet.Cells.SetColumnWidth(0, 20); // Name column
                sheet.Cells.SetColumnWidth(1, 30); // Photo column
                sheet.Cells.SetRowHeight(1, 80);   // Header row
                sheet.Cells.SetRowHeight(2, 120);  // Data row (where picture will appear)

                // -----------------------------------------------------------------
                // 2. Prepare the data source.
                // -----------------------------------------------------------------
                // A tiny 1x1 pixel PNG image encoded in Base64 (transparent).
                const string base64Png = 
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/5+BAQAE/AL+XKXK" +
                    "AAAAAElFTkSuQmCC";

                byte[] pngBytes = Convert.FromBase64String(base64Png);

                // Create a list of Person objects. In a real scenario you would load
                // actual image files from disk, a database, or another source.
                List<Person> persons = new List<Person>
                {
                    new Person("John Doe", pngBytes),
                    new Person("Jane Smith", pngBytes)
                };

                // -----------------------------------------------------------------
                // 3. Bind the data source to the WorkbookDesigner.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // The first parameter is the name used in the smart marker (Person).
                designer.SetDataSource("Person", persons);

                // -----------------------------------------------------------------
                // 4. Process the smart markers – this will replace the markers with
                //    actual data and embed the images.
                // -----------------------------------------------------------------
                designer.Process();

                // -----------------------------------------------------------------
                // 5. Save the result.
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerImageOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
