using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Instantiate a new workbook
        Workbook workbook = new Workbook();

        try
        {
            // Attempt to access a non‑existent built‑in property.
            // This will throw an exception because the property name does not exist.
            var value = workbook.BuiltInDocumentProperties["NonExistentProperty"].Value;
            Console.WriteLine("Property value: " + value);
        }
        catch (Exception ex)
        {
            // Handle the exception and display the error message.
            Console.WriteLine("Exception caught: " + ex.Message);
        }
    }
}