using ReportComposer;
using System.Text.Json;
using System.Text.Json.Nodes;

//Usage: BasicExample [template.docx data.json output.docx]
//Without arguments, runs example 1 (tabular data).
var (templatePath, dataPath, outputPath) = args.Length == 3
	? (args[0], args[1], args[2])
	: (@"CreditProgramCourseStudentList.docx", @"studentList.json", @"list.docx");

//example 1 tabular data
var jsonData = System.IO.File.ReadAllText(dataPath);

var json = JsonSerializer.Deserialize<JsonNode>(jsonData);

if (json != null && json is JsonObject data)
{
	WordComposer composer = new WordComposer(templatePath, data);

	composer.SaveToFile(outputPath);
}

//var imgPath = @"J:\Software\DocXGenerator\Examples\Workspace\imageSample.jpg";

//var bytes=File.ReadAllBytes(imgPath);

//var base64String=Convert.ToBase64String(bytes);

//var jsonStr = "{\"data\":\"" + base64String + "\"}";

//File.WriteAllText(@"J:\Software\DocXGenerator\Examples\Workspace\imageData.json", jsonStr);
//return;
//example 2 image data
//var jsonData = System.IO.File.ReadAllText(@"imageData.json");

//var json = JsonSerializer.Deserialize<JsonNode>(jsonData);

//if (json != null && json is JsonObject data1)
//{
//	WordComposer composer = new WordComposer(@"imageTemplate.docx", data1);

//	composer.SaveToFile(@"imageResult.docx");
//}