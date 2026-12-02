# DocX Generator

DocX Generator turns a Word template (`.docx`) and JSON data into a finished Word report.

You design the template in Microsoft Word like any other document. Where data should go, you add a **Plain Text Content Control** that holds a short **directive** such as `@{Name}` or `@RowRepeat[i]{Results}`. DocX Generator reads the JSON, carries out the directives, and writes a new `.docx`.

📖 **Full documentation:** [github.com/Mohamed1984/DoxXGenerator](https://github.com/Mohamed1984/DoxXGenerator#readme)

## Features

- Templates are ordinary Word files, so non-developers can design them.
- Binds any JSON document, including nested objects and arrays.
- Repeated sections, dynamic table rows and columns, and conditional rows and columns.
- Image binding from Base64 data.
- Processes the document body, headers and footers.
- Targets .NET Standard 2.0 (.NET Framework 4.6.1+, .NET Core 2.0+, .NET 5–9).

## Quick start

**Template** (each `@…` directive is inside its own content control):

![Word template](https://raw.githubusercontent.com/Mohamed1984/DoxXGenerator/master/docs/images/word_template.png)

**Data** (`data.json`):

```json
{
  "StudentData": [
    { "Name": "Ahmed", "Results": [ { "CourseName": "Math", "Mark": 45 }, { "CourseName": "Physics", "Mark": 76 } ] },
    { "Name": "John",  "Results": [ { "CourseName": "Math", "Mark": 71 }, { "CourseName": "Physics", "Mark": 87 } ] }
  ]
}
```

**Code:**

```csharp
using ReportComposer;          // namespace of DocX Generator
using System.IO;
using System.Text.Json.Nodes;

var json = JsonNode.Parse(File.ReadAllText("data.json"));

if (json is JsonObject data)
{
    var composer = new WordComposer("template.docx", data);
    composer.SaveToFile("result.docx");     // or SaveToFile(stream)
}
```

## Directives

| Directive | Purpose |
|---|---|
| `@{expr}` | Insert a value |
| `@[ctx]{expr}` | Insert a value, resolved against the named context `ctx` |
| `@Context{expr}` / `@Context[ctx]{expr}` … `@EndContext` | Make `expr` the current context, optionally named |
| `@Repeat{expr}` … `@EndRepeat` | Repeat a block once per array item |
| `@RowRepeat[i]{expr}` / `@RowRepeat[i,n]{expr}` | Repeat a table row (or a group of `n` rows) per item |
| `@ColRepeat[i]{expr}` / `@ColRepeat[i,n]{expr}` | Repeat a table column (or a group of `n` columns) per item |
| `@RowShow{expr}` / `@RowHide{expr}` | Keep or remove a table row based on a boolean |
| `@ColShow{expr}` / `@ColHide{expr}` | Keep or remove a table column based on a boolean |
| `@Image{expr}` | Replace a placeholder image with Base64 data (put it in the image's alt text) |

Binding expressions use dot and index paths, such as `Address.City`, `Results[0].Mark` or `Results[#i].Mark`, where `#i` is the index variable of an enclosing `@RowRepeat` / `@ColRepeat`.

See the [directive reference](https://github.com/Mohamed1984/DoxXGenerator#5-directive-reference) for details and examples.

## License

[MIT](https://github.com/Mohamed1984/DoxXGenerator/blob/master/LICENSE.txt)
