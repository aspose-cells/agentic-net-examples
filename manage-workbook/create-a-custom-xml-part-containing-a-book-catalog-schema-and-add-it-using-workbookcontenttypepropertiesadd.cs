// Title: How to embed a book catalog XSD as a custom XML part in an Excel workbook using Aspose.Cells Workbook.ContentTypeProperties.Add (C#)
// Common Searches: C# Aspose.Cells add custom XML part with XSD schema to a new workbook | Using Workbook.ContentTypeProperties.Add to store an XML schema in an .xlsx file | How to set a non‑nillable content type property for a custom XML part in Aspose.Cells | Embedding book catalog XSD into Excel using Aspose.Cells ContentTypeProperties | Save custom XML schema as a content type property in Aspose.Cells C# example
// Tags: add custom xml part Aspose.Cells C# | Workbook.ContentTypeProperties.Add usage | embed xsd schema in xlsx file | configure non-nillable content type property | book catalog schema custom xml in Excel

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCustomXmlPartDemo
{
    // The example creates a new Workbook, defines a book catalog XSD schema as a string, adds it as a custom XML part named "BookCatalogSchema" via Workbook.ContentTypeProperties.Add with type "xml", marks the property as non‑nillable, saves the workbook as an .xlsx file, and prints the property details to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Define a simple Book Catalog XML schema (XSD) as a string.
                // This schema describes a catalog containing multiple books.
                string bookCatalogSchema = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Catalog'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Book' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Title'  type='xs:string'/>
              <xs:element name='Author' type='xs:string'/>
              <xs:element name='ISBN'   type='xs:string'/>
              <xs:element name='Price'  type='xs:decimal'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                // Add the XML schema as a custom content type property.
                // Name: "BookCatalogSchema"
                // Value: the XSD string defined above
                // Type: "xml" (a custom type identifier; Aspose.Cells does not enforce the value)
                int propertyIndex = workbook.ContentTypeProperties.Add("BookCatalogSchema", bookCatalogSchema, "xml");

                // Optionally configure the property (e.g., indicate it cannot be null)
                ContentTypeProperty schemaProperty = workbook.ContentTypeProperties[propertyIndex];
                schemaProperty.IsNillable = false;

                // Save the workbook to verify that the property is persisted.
                string outputPath = "BookCatalogWithSchema.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Custom XML part added as ContentTypeProperty:");
                Console.WriteLine($"  Name : {schemaProperty.Name}");
                Console.WriteLine($"  Type : {schemaProperty.Type}");
                Console.WriteLine($"  IsNillable : {schemaProperty.IsNillable}");
                Console.WriteLine($"  Value length : {schemaProperty.Value?.Length ?? 0} characters");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook or adding the custom XML part:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
