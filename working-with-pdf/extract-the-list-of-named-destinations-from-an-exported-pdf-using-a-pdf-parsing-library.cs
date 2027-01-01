using System;
using System.IO;
using System.Reflection;

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <pdf-file-path>");
            return;
        }

        string pdfPath = args[0];

        // Prevent FileNotFoundException for the PDF file
        if (!File.Exists(pdfPath))
        {
            Console.WriteLine($"Error: The file \"{pdfPath}\" does not exist.");
            return;
        }

        try
        {
            // Load Aspose.Pdf assembly dynamically to avoid compile‑time dependency
            string assemblyPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Pdf.dll");
            if (!File.Exists(assemblyPath))
            {
                Console.WriteLine("Aspose.Pdf.dll not found. Please ensure the Aspose.Pdf library is available.");
                return;
            }

            Assembly pdfAssembly = Assembly.LoadFrom(assemblyPath);
            Type documentType = pdfAssembly.GetType("Aspose.Pdf.Document");
            if (documentType == null)
            {
                Console.WriteLine("Failed to load Aspose.Pdf.Document type.");
                return;
            }

            // Create a new Document instance (new Document(pdfPath))
            object pdfDocument = Activator.CreateInstance(documentType, pdfPath);

            // Access the NamedDestinations collection
            PropertyInfo namedDestinationsProp = documentType.GetProperty("NamedDestinations");
            var namedDestinations = namedDestinationsProp?.GetValue(pdfDocument) as System.Collections.IEnumerable;
            if (namedDestinations == null)
            {
                Console.WriteLine("No named destinations were found in the PDF.");
                return;
            }

            // Check if the collection contains any items
            PropertyInfo countProp = namedDestinations.GetType().GetProperty("Count");
            int count = (int)(countProp?.GetValue(namedDestinations) ?? 0);
            if (count == 0)
            {
                Console.WriteLine("No named destinations were found in the PDF.");
                return;
            }

            Console.WriteLine($"Named destinations found in \"{Path.GetFileName(pdfPath)}\":");

            // Iterate through each named destination
            foreach (var namedDest in namedDestinations)
            {
                Type ndType = namedDest.GetType();
                string name = ndType.GetProperty("Name")?.GetValue(namedDest) as string;
                Console.WriteLine($"- Name: {name}");

                // Retrieve destination details (if any)
                var destination = ndType.GetProperty("Destination")?.GetValue(namedDest);
                if (destination != null)
                {
                    var destType = destination.GetType();
                    var pageNumberProp = destType.GetProperty("PageNumber");
                    if (pageNumberProp != null)
                    {
                        object pageNumber = pageNumberProp.GetValue(destination);
                        Console.WriteLine($"  Target Page: {pageNumber}");
                    }
                    else
                    {
                        // Fallback for destinations without a PageNumber property
                        Console.WriteLine($"  Destination Type: {destType.Name}");
                    }
                }
                else
                {
                    Console.WriteLine("  Destination: null");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the PDF: {ex.Message}");
        }
    }
}