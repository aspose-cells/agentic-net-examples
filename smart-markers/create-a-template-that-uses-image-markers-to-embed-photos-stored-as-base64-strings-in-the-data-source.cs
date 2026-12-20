// Title: Create an Excel template with image smart markers that embed Base64‑encoded photos using Aspose.Cells for .NET (C#)
// Common Searches: how to use Aspose.Cells WorkbookDesigner to insert Base64 images into Excel cells with smart markers in C# | C# example for binding a list of objects containing Base64 photo strings to &Image smart markers | embed PNG byte array into Excel using Aspose.Cells image smart marker | generate Excel report with photos from Base64 strings using Aspose.Cells .NET | smart marker syntax for image insertion in Aspose.Cells workbook designer
// Tags: Aspose.Cells image smart marker byte array | WorkbookDesigner bind collection Base64 images | C# embed Base64 photo into Excel cell | smart markers template with image data | Excel generation with embedded pictures using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ImageMarkerTemplate
{
    // Simple POCO representing a person with a name and a photo stored as a Base64 string
    // The sample defines a Person class with a name and a Base64‑encoded photo, converts the string to a byte array, creates a workbook containing text and image smart markers (&=$Person.Name and &Image.Person.Photo), binds a list of Person objects to the WorkbookDesigner, processes the markers so the decoded images are embedded into the cells, and saves the result as ImageMarkerResult.xlsx.
    public class Person
    {
        public string Name { get; set; }

        // Base64 representation of the image (e.g., PNG or JPEG)
        public string PhotoBase64 { get; set; }

        // Helper to get the raw bytes required by Aspose.Cells image marker
        public byte[] PhotoBytes => string.IsNullOrEmpty(PhotoBase64) ? null : Convert.FromBase64String(PhotoBase64);
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample data (in a real scenario this would come from
                //    an external source such as a database, web service, etc.)
                // -----------------------------------------------------------------
                var persons = new List<Person>
                {
                    new Person
                    {
                        Name = "John Doe",
                        // A tiny 1x1 pixel PNG (transparent) encoded as Base64 – replace with real data
                        PhotoBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8Xw8AAukB9W6XK6cAAAAASUVORK5CYII="
                    },
                    new Person
                    {
                        Name = "Jane Smith",
                        // Another tiny PNG (red pixel) encoded as Base64 – replace with real data
                        PhotoBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8z8AARwMDAwMABgAB/6XcVQAAAABJRU5ErkJggg=="
                    }
                };

                // -----------------------------------------------------------------
                // 2. Create a workbook that will act as the template.
                //    The template contains smart markers for text and images.
                // -----------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Photo");

                // Row 2 – smart markers for the collection.
                //   &=$Person.Name   – text marker (the "$" tells the designer to treat it as a variable)
                //   &Image.Person.Photo – image marker (expects a byte[] property)
                sheet.Cells["A2"].PutValue("&=$Person.Name");
                sheet.Cells["B2"].PutValue("&Image.Person.Photo");

                // -----------------------------------------------------------------
                // 3. Configure the WorkbookDesigner.
                // -----------------------------------------------------------------
                var designer = new WorkbookDesigner(workbook);

                // Bind the collection to the name "Person". The designer will repeat the
                // marker row for each element in the collection.
                designer.SetDataSource("Person", persons);

                // Process the smart markers. The image marker will automatically decode the
                // byte[] returned by Person.PhotoBytes and embed the picture into the cell.
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the result.
                // -----------------------------------------------------------------
                const string outputPath = "ImageMarkerResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook generated successfully: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                // Any unexpected error should be reported – never hide failures.
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
