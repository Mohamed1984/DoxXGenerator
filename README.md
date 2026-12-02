# DocX Generator

[![NuGet](https://img.shields.io/nuget/v/DocXGenerator.svg)](https://www.nuget.org/packages/DocXGenerator)
[![NuGet downloads](https://img.shields.io/nuget/dt/DocXGenerator.svg)](https://www.nuget.org/packages/DocXGenerator)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE.TXT)

DocX Generator turns a Word template (`.docx`) and JSON data into a finished Word report.

You design the template in Microsoft Word like any other document: fonts, tables, headers, images, page layout. Where data should go, you add a **content control** that holds a short **directive** such as `@{Name}` or `@RowRepeat[i]{Results}`. DocX Generator reads the JSON, carries out the directives, and writes a new `.docx`. Because the data is JSON, nested objects and lists map directly onto the report.

## Contents

1. [Features](#1-features)
2. [Installation](#2-installation)
3. [Quick start](#3-quick-start)
4. [Writing templates](#4-writing-templates)
5. [Directive reference](#5-directive-reference)
6. [Binding expression reference](#6-binding-expression-reference)
7. [API reference](#7-api-reference)
8. [Limitations and troubleshooting](#8-limitations-and-troubleshooting)
9. [Examples in this repository](#9-examples-in-this-repository)
10. [Support and license](#10-support-and-license)

## 1. Features

- **Templates are ordinary Word files.** Non-developers can design and update reports in Word.
- **JSON data source.** You can bind any JSON document, including nested objects and arrays.
- **Value binding** with dot and index paths, for example `@{Students[2].Address.City}`.
- **Repeated sections.** `@Repeat` copies any block of the document (paragraphs, tables, images) once for each item in a list.
- **Dynamic tables.** Tables can grow by rows (`@RowRepeat`) or by columns (`@ColRepeat`), and a single item can span several rows or columns.
- **Conditional rows and columns.** `@RowShow`, `@RowHide`, `@ColShow` and `@ColHide` keep or remove them based on a boolean flag.
- **Contexts.** Shorter binding paths, plus named contexts for reaching outer data.
- **Image binding.** Placeholder images are replaced with Base64 image data.
- **Formatting is kept.** Output text uses the formatting of the content control it replaces.
- **Headers and footers** are processed as well as the document body.
- Targets **.NET Standard 2.0**, so it runs on .NET Framework 4.6.1+, .NET Core 2.0+ and .NET 5/6/7/8/9.

## 2. Installation

Install from [NuGet](https://www.nuget.org/packages/DocXGenerator).

.NET CLI:

```bash
dotnet add package DocXGenerator
```

Package Manager Console in Visual Studio:

```powershell
Install-Package DocXGenerator
```

Or add a `PackageReference` to your project file:

```xml
<PackageReference Include="DocXGenerator" Version="1.0.15" />
```

The package depends on `DocumentFormat.OpenXml` (3.x) and `System.Text.Json` (8.x), which NuGet installs for you.

> **Note:** the NuGet package is called `DocXGenerator`, but the C# namespace is `ReportComposer`.

## 3. Quick start

This example builds a report that lists each student's course results.

### Step 1: Prepare the data

Save the following as `data.json`:

```json
{
  "StudentData": [
    {
      "Name": "Ahmed",
      "Results": [
        { "CourseName": "Math",    "Mark": 45 },
        { "CourseName": "Physics", "Mark": 76 }
      ]
    },
    {
      "Name": "John",
      "Results": [
        { "CourseName": "Math",    "Mark": 71 },
        { "CourseName": "Physics", "Mark": 87 }
      ]
    },
    {
      "Name": "Kassem",
      "Results": [
        { "CourseName": "Math",    "Mark": 67 },
        { "CourseName": "Physics", "Mark": 91 }
      ]
    }
  ]
}
```

### Step 2: Design the template

Open Microsoft Word and create `template.docx`:

![Word template file](docs/images/word_template.png)

Each directive (each piece of text that starts with `@`) is typed inside its own **Plain Text Content Control**. Section 4 shows how to insert one.

![plain text content control](docs/images/plain_text_control.png)

What each directive in this template does:

| Directive | Effect |
|---|---|
| `@Repeat{StudentData}` … `@EndRepeat` | Repeats everything between the two controls once for each student. Inside the block, paths are relative to the current student. |
| `@{Name}` | Inserts the current student's `Name`. |
| `@RowRepeat[i]{Results}` | Repeats the table row once for each item in `Results`. In that row, `#i` is replaced by the item index (0, 1, 2, …). |
| `@{Results[#i].CourseName}`, `@{Results[#i].Mark}` | Insert the course name and mark of item `i`. |

### Step 3: Generate the report

```csharp
using ReportComposer;
using System.IO;
using System.Text.Json;
using System.Text.Json.Nodes;

var json = JsonNode.Parse(File.ReadAllText("data.json"));

if (json is JsonObject data)
{
    var composer = new WordComposer("template.docx", data);
    composer.SaveToFile("result.docx");
}
```

### Result

![result report](docs/images/result_report_file.png)

## 4. Writing templates

### 4.1 Inserting a content control

All directives except `@Image` go inside a Word content control.

1. Show the **Developer** tab: **File → Options → Customize Ribbon**, then tick **Developer**.
2. Put the cursor where the directive should go.
3. Click **Developer → Controls → Plain Text Content Control** (the `Aa` icon).
4. Type the directive into the control, for example `@{Name}`.

Turning on **Developer → Design Mode** makes the control boundaries visible, which helps when editing a template.

### 4.2 How content controls are treated

- A content control whose text starts with `@` is treated as a directive. All other content controls are left as they are.
- A control can be **inline** (inside a paragraph), **block-level** (a paragraph of its own), or a **whole table cell**. Bindings work in all three.
- The output text uses the formatting of the content control: font, size, bold, color, and paragraph or cell properties. To style a value, format the control in the template.
- Directive controls are removed from the output. Bound values replace them, and structural directives such as `@Repeat` disappear.
- Directives work in the **document body, headers and footers**.

### 4.3 How data is located

Every binding path is resolved against the **current context**, a JSON object:

- At the start of the document, the context is the root JSON object.
- `@Context{path}` makes `path` the current context until the matching `@EndContext`.
- Inside `@Repeat{list}`, the context is the current item of `list`.
- `@RowRepeat` and `@ColRepeat` **do not** change the context. Instead they supply an index variable (`#i`) that you use inside your paths.

## 5. Directive reference

### Summary

| Directive | Purpose | Where to place it |
|---|---|---|
| `@{expr}` | Insert a value | Anywhere |
| `@[ctx]{expr}` | Insert a value, resolved against the named context `ctx` | Anywhere |
| `@Context{expr}` … `@EndContext` | Make `expr` the current context | Anywhere (as a pair) |
| `@Context[ctx]{expr}` … `@EndContext` | Same, and give the context a name | Anywhere (as a pair) |
| `@Repeat{expr}` … `@EndRepeat` | Repeat a block once per array item | Anywhere (as a pair) |
| `@RowRepeat[i]{expr}` | Repeat a table row once per array item | A cell in the template row |
| `@RowRepeat[i,n]{expr}` | Repeat a group of `n` rows once per array item | A cell in the first row of the group |
| `@ColRepeat[i]{expr}` | Repeat a table column once per array item | A cell in the template column |
| `@ColRepeat[i,n]{expr}` | Repeat a group of `n` columns once per array item | A cell in the first column of the group |
| `@RowShow{expr}` / `@RowHide{expr}` | Keep or remove a table row | A cell in that row |
| `@ColShow{expr}` / `@ColHide{expr}` | Keep or remove a table column | A cell in that column |
| `@Image{expr}` | Replace an image with Base64 data | The image's **alt text** (not a content control) |

In this table, `expr` is a [binding expression](#6-binding-expression-reference), `ctx` is a context name, and `i` is an index variable name. Names may contain letters, digits and underscores.

---

### 5.1 Binding: `@{expr}`

Inserts the value found at `expr` in place of the content control.

```text
Student: @{Name}
City:    @{Address.City}
First:   @{Results[0].CourseName}
```

How values are written:

| JSON value | Output |
|---|---|
| String | The text, without quotes |
| Number | The number as written in the JSON, e.g. `76`, `3.5` |
| Boolean | `true` / `false` |
| Object / array | Its JSON text |
| `null` or missing | Nothing is replaced, and the directive text stays in the document |

**Named context form:** `@[ctx]{expr}` resolves `expr` against the context named `ctx` instead of the current one. See [5.2](#52-context-context--endcontext).

---

### 5.2 Context: `@Context` … `@EndContext`

Opens a scope in which paths are relative to the object at `expr`. This shortens long paths.

```text
@Context{School.Principal}
Name:  @{Name}
Phone: @{Contact.Phone}
@EndContext
```

Without the context you would write `@{School.Principal.Name}` and `@{School.Principal.Contact.Phone}`.

**Named contexts:** `@Context[name]{expr}` also gives the context a name. A named context stays reachable from inner scopes through `@[name]{...}`, even after other contexts have been opened inside it:

```text
@Context[school]{School}
  @Repeat{Classes}
    Class @{Title} at @[school]{Name}
  @EndRepeat
@EndContext
```

Rules:

- `expr` must resolve to a JSON **object**, not an array or a plain value.
- Every `@Context` needs a matching `@EndContext`. Contexts can be nested.

---

### 5.3 Repeat: `@Repeat` … `@EndRepeat`

Copies the template content between `@Repeat{expr}` and `@EndRepeat` once for each item in the array at `expr`. In each copy, the current context is that item.

```text
@Repeat{StudentData}
Student Name: @{Name}
[ table of results ]
@EndRepeat
```

Rules:

- `expr` must resolve to an array of **objects**. To list plain values (strings or numbers), use `@RowRepeat` with an index instead.
- The repeated region is everything from the `@Repeat` control to the `@EndRepeat` control, measured at the level of their nearest common parent:
  - If both controls are in **their own paragraphs** in the body, every paragraph, table and image between them is repeated.
  - If both controls are in the **same paragraph**, only the inline content between them is repeated.
- `@Repeat` blocks can be nested.
- An empty array removes the block from the output.

---

### 5.4 Row repeat: `@RowRepeat[i]{expr}` and `@RowRepeat[i,n]{expr}`

Repeats a table row once for each item in the array at `expr`. Put the directive in any cell of the template row. In each copy, every occurrence of `#i` in that row's content controls is replaced by the zero-based item index.

| Course Name | Mark |
|---|---|
| `@RowRepeat[i]{Results}` `@{Results[#i].CourseName}` | `@{Results[#i].Mark}` |

With `n` (row span), a group of `n` consecutive rows is repeated for each item: the row that holds the directive and the `n − 1` rows below it. This is useful when one record needs two lines:

| | |
|---|---|
| `@RowRepeat[s,2]{Students}` `@{Students[#s].Name}` | `@{Students[#s].Id}` |
| `@{Students[#s].Address}` | `@{Students[#s].Phone}` |

Rules:

- `@RowRepeat` **does not change the context**. Write paths from the current context and use `#i` to select the item, for example `@{Results[#i].Mark}`.
- Because `#i` is just an index, the array items can be plain values: `@{Tags[#i]}`.
- Rows above and below the template rows, such as headers and totals, are not affected.

---

### 5.5 Column repeat: `@ColRepeat[i]{expr}` and `@ColRepeat[i,n]{expr}`

Works like `@RowRepeat`, but for columns. Put the directive in any cell of the template column. That column is copied once per item in **every row of the table**, and `#i` is replaced by the item index.

| Student | `@ColRepeat[c]{Courses}` `@{Courses[#c].Name}` |
|---|---|
| Ahmed | `@{Marks[#c]}` |

With `n` (column span), `n` adjacent columns are repeated together for each item, starting with the column that holds the directive.

Like `@RowRepeat`, it does not change the context.

---

### 5.6 Row show/hide: `@RowShow{expr}` and `@RowHide{expr}`

Removes a table row depending on a boolean value.

| Directive | Row is kept when | Row is removed when |
|---|---|---|
| `@RowShow{expr}` | `expr` is `true` | `expr` is `false` |
| `@RowHide{expr}` | `expr` is `false` | `expr` is `true` |

Place the directive in any cell of the row. If the row is kept, the directive control is removed.

You can combine these directives with `@RowRepeat` to filter items row by row:

| | |
|---|---|
| `@RowRepeat[i]{Items}` `@RowShow{Items[#i].Visible}` `@{Items[#i].Name}` | `@{Items[#i].Price}` |

`expr` must point to a JSON boolean (`true` / `false`).

---

### 5.7 Column show/hide: `@ColShow{expr}` and `@ColHide{expr}`

These work like the row versions, but remove a whole column in every row of the table. Place the directive in any cell of the column.

```json
{ "ShowGrades": false }
```

| Name | `@ColShow{ShowGrades}` Grade |
|---|---|

With `ShowGrades: false`, the Grade column is removed from the output.

---

### 5.8 Image: `@Image{expr}`

Replaces a placeholder image with image data from the JSON.

1. Insert a placeholder picture in the template and set its size, position, border, caption and wrapping.
2. Right-click the picture, choose **Edit Alt Text** (or **View Alt Text**), and enter the directive as the description, for example `@Image{Photo}`.
3. In the JSON, store the image as a **Base64 string**:

```json
{ "Photo": "/9j/4AAQSkZJRgABAQEAYABgAAD..." }
```

Generating the value in C#:

```csharp
var base64 = Convert.ToBase64String(File.ReadAllBytes("photo.jpg"));
```

Rules:

- The new image keeps the placeholder's **size and layout**. It is scaled to fill the placeholder's frame.
- Use the **same image format** as the placeholder (for example a JPEG placeholder for JPEG data). The new image is stored with the placeholder's content type.
- Use the raw Base64 string, without a `data:image/...;base64,` prefix.
- `expr` is resolved against the current context, so `@Image{Photo}` works inside `@Repeat`.
- Image binding is supported in the document body only, not in headers or footers.

## 6. Binding expression reference

A binding expression is a path from the current context to a JSON value.

### Syntax

```text
expression := segment ( "." segment )*
segment    := name ( "[" index "]" )?
name       := letter-or-underscore ( letter | digit | underscore )*
index      := non-negative integer  |  "#" indexVariable
```

### Examples

| Expression | Meaning |
|---|---|
| `Name` | Property `Name` of the current context |
| `Address.City` | Property `City` of the object `Address` |
| `Results[0]` | First item of the array `Results` |
| `Results[1].Mark` | `Mark` of the second item of `Results` |
| `Data[3].Students[#i].Name` | `Name` of item `i` of `Students`, inside item 3 of `Data` |
| `Results[#i].Mark` | `Mark` of item `i`, where `i` is the index variable of an enclosing `@RowRepeat` / `@ColRepeat` |

### Where expressions are resolved

| Form | Resolved against |
|---|---|
| `@{expr}` | The current (innermost) context |
| `@[ctx]{expr}` | The context named `ctx` |
| `@Context{expr}`, `@Repeat{expr}`, `@RowRepeat[..]{expr}`, `@ColRepeat[..]{expr}`, `@RowShow{expr}`, `@RowHide{expr}`, `@ColShow{expr}`, `@ColHide{expr}`, `@Image{expr}` | The current (innermost) context |

### Not supported

- Several indexes in one segment, such as `Matrix[0][1]`. Wrap the inner array in an object instead.
- Property names with spaces, hyphens or other punctuation, such as `"First Name"`. Use letters, digits and underscores only.
- Negative indexes, arithmetic, functions, or format strings. Format values (dates, currency, decimals) before you build the JSON.

## 7. API reference

Namespace: `ReportComposer`

### `WordComposer` class

```csharp
public class WordComposer
{
    public WordComposer(string templateFilePath, JsonObject jsonData);

    public void SaveToFile(string fileName);
    public void SaveToFile(Stream file);
}
```

| Member | Description |
|---|---|
| `WordComposer(string templateFilePath, JsonObject jsonData)` | Loads the template into memory. The template file is opened read-only and is never modified. `jsonData` is the root context. |
| `SaveToFile(string fileName)` | Fills the template with the data and writes the report to `fileName`, overwriting any existing file. |
| `SaveToFile(Stream file)` | Fills the template with the data and writes the report to a stream you provide. The stream is not closed or rewound. |

Create a new `WordComposer` for each report you generate, and call `SaveToFile` only once per instance.

If the template has no main document part, or a `@Repeat` / `@EndRepeat` pair has no common parent element, `SaveToFile` throws `System.ComponentModel.DataAnnotations.ValidationException`.

### Usage patterns

**From a C# object instead of a JSON file:**

```csharp
var model = new { Title = "Monthly Report", Items = items };

var data = (JsonObject)JsonSerializer.SerializeToNode(model)!;

new WordComposer("template.docx", data).SaveToFile("report.docx");
```

**To memory, for example to return a file from ASP.NET Core:**

```csharp
var composer = new WordComposer("template.docx", data);

var output = new MemoryStream();
composer.SaveToFile(output);
output.Position = 0; // rewind before reading

return File(output,
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "report.docx");
```

## 8. Limitations and troubleshooting

### A directive appears as plain text in the output

When a directive cannot be resolved, it is left in the document unchanged. Check the following:

- The path exists in the JSON and matches its **case** (`Name` ≠ `name`).
- The value is not `null`.
- The directive is inside a **content control** (or, for `@Image`, in the picture's alt text). Plain typed text is ignored.
- The spelling is exact, with no typing errors in brackets: `@RowRepeat[i]{List}`, not `@RowRepeat(i){List}`.
- Inside `@Repeat` or `@Context`, the path is **relative** to the current item, not to the root.

### Reaching data outside the current context

Inside a context you can only reach outer data through a **named** context. The root object cannot be named. If you need top-level values inside a `@Repeat`, wrap your data in one property and open it as a named context:

```json
{ "Report": { "Title": "Results 2025", "Students": [ ... ] } }
```

```text
@Context[r]{Report}
  @Repeat{Students}
    @{Name} — @[r]{Title}
  @EndRepeat
@EndContext
```

### Other limitations

- `@Context` and `@Repeat` items must be JSON objects. If a `@Context` path cannot be resolved, the matching `@EndContext` still closes a scope, which can make the bindings after it resolve against the wrong data.
- `@RowShow`, `@RowHide`, `@ColShow` and `@ColHide` need a real JSON boolean. A string such as `"true"` causes an exception.
- Index variables are replaced as plain text. With a variable `i`, any `#i…` text in the row is affected, including `#id`. Use distinct names when you nest repeats, such as `r` and `c`.
- Images are bound in the document body only, not in headers or footers.
- Values are written as-is. Format numbers and dates before you build the JSON.

## 9. Examples in this repository

| Path | Contents |
|---|---|
| [`Examples/BasicExample/Program.cs`](Examples/BasicExample/Program.cs) | Console app that generates a report from a template and JSON |
| [`Examples/Workspace/template.docx`](Examples/Workspace/template.docx) + [`data.json`](Examples/Workspace/data.json) | The quick start example from this README |
| [`Examples/Workspace/CreditProgramCourseStudentList.docx`](Examples/Workspace/CreditProgramCourseStudentList.docx) + [`studentList.json`](Examples/Workspace/studentList.json) | A tabular student list (right-to-left Arabic content) |
| [`Examples/Workspace/imageTemplate.docx`](Examples/Workspace/imageTemplate.docx) + [`imageData.json`](Examples/Workspace/imageData.json) | Image binding with `@Image` |

The example reads its template and JSON from the current directory. To run it, start from `Examples/Workspace`:

```bash
cd Examples/Workspace
dotnet run --project ../BasicExample/BasicExample.csproj --no-launch-profile
```

## 10. Support and license

Bug reports and feature requests are welcome on the [GitHub issue tracker](https://github.com/Mohamed1984/DoxXGenerator/issues), and so are pull requests.

If DocX Generator saves you time, you can support its development with a donation:

[![Donate with PayPal](docs/images/paypal-donate-button.png)](https://paypal.me/MohamedHamdy1984?country.x=EG&locale.x=en_US)

DocX Generator is released under the [MIT License](LICENSE.TXT).
