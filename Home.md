# Stand-alone ASP.NET web application that generates invoices in PDF using Aspose.Words for .NET from user input
## Introduction:
Aspose.Words.Asp.Net is a web based application to generate PDF invoices online, invoice sender will input product name, details, price and his company’s log and press generate invoice button and invoice will be generated.
## About Aspose.Words: 
Aspose.Words for .NET is an advanced component and class library for .NET that enables you to perform a wide range of document processing tasks directly within your .NET applications.Aspose.Words for .NET supports DOC, OOXML, RTF, HTML, OpenDocument, PDF, XPS, EPUB and other formats. With Aspose.Words you can view, generate, modify, convert, render and print documents without using Microsoft Word.
## Designing a MailMerge Template
You need to design a template for the invoices, add MergeFields so that you can merge them with user's input programmatically.
## Adding References: 
Before you take the leap, get a few things in order, all you need to do is, add a reference of Aspose.Words using package manager console in visual studio.

Install-Package Aspose.Words

## Design a Web Form
Design a simple web input form, where invoice sender will input important information, like this,
https://www.dropbox.com/s/eyclz46wiowb8c1/form.PNG?dl=0
## Generate Invoice in PDF: 
Initiate new objects 

Document doc = new Document();

and

DocumentBuilder builder = new DocumentBuilder(doc);

1. Get the MailMerge template from the folder 

            string templatePath = Server.MapPath("~/Template/");
            //string logoPath = Server.MapPath("~/App_Data/"); 
            Document doc = new Document(templatePath + "MailMerge Template.docx");

2. Merge the user's input values with MergeFields in the template
you can get help from here too

http://www.aspose.com/docs/display/wordsnet/How+to++Execute+Simple+Mail+Merge

  doc.MailMerge.Execute(new string[] { "CompanyName", "Email", "Address", "MyImage", "ClientName", "ClientEmail",       "ClientAddress" },new object[] { comname.Value, compmail.Value, add.Value, File.ReadAllBytes(pathOfLogo), cname.Value, mail.Value, clientaddress.Value});

3. Merge items entered in data grid view with mergefield table in the template, for this purpose you need to fetch rows from the datagridview, store rows in datarow, load datarow in datatable and in the end load datatable in dataset.
And finally 

 doc.MailMerge.ExecuteWithRegions(dSet);

4. Add logo on the invoice

         if (Request.Files.Count > 0)
         {
         var file2 = Request.Files[0];

         if (file2 != null && file2.ContentLength > 0)
         {

                    var fileName = Path.GetFileName(file2.FileName);
                    var pathOfLogo = Path.Combine(Server.MapPath("~/App_Data/"), fileName);
                    file2.SaveAs(pathOfLogo); 
 
         }
         }

now fetch this uploaded image and merge it with image mergefield on the document

5. Saving the invoice 

 string filename = "Invoice.pdf";

 Response.Redirect("~/Files/"+filename+"");

As you will press the generate invoice button, invoice will appear in browser in same tab, you can view it, print it or download it to your desired location.

## Generated PDF Invoice: 
https://www.dropbox.com/s/92juw3ss1fk8l2q/pdf.PNG?dl=0
## Facing missing reference errors:
If you face errors like missing references, then it's mean you need to update your nuget package, right click on solution and select "enable nuget package restore", then build it again.