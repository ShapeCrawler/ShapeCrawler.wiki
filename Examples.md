# Text

## Text Margins

```c#
using var pres = new Presentation("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName("AutoShape 1");
var textBox = shape.TextBox!;

var leftMargin = textBox.LeftMargin;
var topMargin = textBox.TopMargin;
```

## Autofit

```c#
using var pres = new Presentation("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName("AutoShape 1");
var textFrame = shape.TextBox!;

textFrame.AutofitType = AutofitType.Resize;

pres.Save();
```

## Alignment and Hyperlink

```c#
using var pres = new Presentation("text.pptx");
var autoShape = pres.Slides[0].Shapes.GetByName("TextBox 1");
var paragraph = autoShape.TextBox.Paragraphs[0];

// get alignment
var alignment = paragraph.HorizontalAlignment;

// update alignment
paragraph.HorizontalAlignment = TextHorizontalAlignment.Center;

// add/update Hyperlink
paragraph.Portions[0].Link!.AddFile("https://github.com/ShapeCrawler/ShapeCrawler");
```

## Add/Update Paragraph Bullet

```c#
using var pres = new Presentation("text.pptx");
var textBox = pres.Slides[0].Shapes.GetByName("TextBox 1");
var bullet = textBox.TextBox!.Paragraphs[0].Bullet;

bullet.Type = BulletType.Character;
bullet.Character = "*";
bullet.Size = 100;
bullet.FontName = "Arial";

pres.Save();
```
## Replace text

Replace all text on the first slide:

```c#
using var pres = new Presentation("some.pptx");
var textFrames = pres.Slides[0].TextBoxs();

foreach (var textFrame in textFrames)
{
    textFrame.Text = "some text";
}

pres.Save();
```

## Highlight Text
```c#
using var pres = new Presentation("some.pptx");
var textBox = pres.Slides[0].Shapes.GetByName("TextBox 1");
var textPortion = textBox.TextBox!.Paragraphs[0].Portions[0];

// Set predefined color
textPortion.TextHighlightColor = Color.Black;

// Set color by its hexadecimal code
var greenColor = Color.FromHex("00ff00");
textPortion.TextHighlightColor = greenColor;

pres.Save();
```

# Table

## Table properties

```c#
using var pres = new Presentation("helloWorld.pptx");
var slide = pres.Slides.First();

// get table
var table = (ITable)slide.Shapes.First(sp => sp is ITable);

// get number of rows
var rowsCount = table.Rows.Count;

// get number of cells
var cellsCount = table.Rows[0].Cells.Count;

// print message if cell is part of a merged cells group
foreach (var row in table.Rows)
{
    foreach (var cellItem in row.Cells)
    {
        if (cellItem.IsMergedCell)
        {
            Console.WriteLine("The cell is a part of a merged cells group.");
        }
    }
}

// get width of column
var column = table.Columns[0];
var columnWidth = column.Width;

// get height of row
var rowHeight = table.Rows[0].Height;

// get cell that has row == 0 and column == 1
var cell = table[0, 1];
```

## Merge cells

```c#
using var pres = new Presentation("helloWorld.pptx");
var slide = pres.Slides.First();
var table = (ITable)slide.Shapes.First(sp => sp is ITable);

// merge cells
table.MergeCells(table[0,0], table[0, 1]);

// Save changes
pres.Save();
```

## Remove Row by Index

```c#
using var pres = new Presentation("table.pptx");
var slide = pres.Slides[0];
var table = slide.Shapes.GetByName<ITable>("Table 1");

table.Rows.RemoveAt(0);

pres.Save();
```

# Chart

## Chart Properties

```c#
using var pres = new Presentation("helloWorld.pptx");
var slide = pres.Slides.First();

// get chart
var chart = (IChart)slide.Shapes.First(sp => sp is IChart);

// print chart title
if (chart.HasTitle)
{
    Console.WriteLine(chart.Title);
}

if (chart.Type == ChartType.BarChart)
{
    Console.WriteLine("Chart type is BarChart");
}

// update category
chart.Categories[0].Name = "Price";
```

# Color

## Set Shape Fill

```C#
using var pres = new Presentation("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName<IShape>("AutoShape 1");
var shapeFill = shape.Fill;
var greenHex = "00FF00";

shapeFill.SetColor(greenHex);
```

# Copy slide

```c#
using var source = new Presentation("source.pptx");
using var target = new Presentation("target.pptx");

var copyingSlide = source.Slides[0];
target.Slides.Add(copyingSlide);
```

# Line

## Add Line

```c#
using var pres = new Presentation("some.pptx");
var shapes = pres.Slides[0].Shapes;

shapes.AddLine(startPointX: 100, startPointY: 50, endPointX: 100, endPointY: 50);

pres.Save();
```

# Audio

```c#
// add audio shape
using var pres = new Presentation("audio.pptx");
var shapes = pres.Slides[0].Shapes;
using var audioStream = File.OpenRead("audio.mp3");
shapes.AddAudio(x: 300, y: 100, audioStream);
var addedAudio = (IMediaShape)shapes.Last();

pres.Save();

// get byte content
var audioBytes = addedAudio.AsByteArray();

// get MIME type, eg. 'audio/mpeg'
var mime = addedAudio.MIME;

```

# Slide

```c#
using var pres = new Presentation("slide.pptx");
var slide = pres.Slides[0];

// get bytes of background
var bytes = slide.Fill.Picture!.AsByteArray();
```

# Slide Master

```c#
// open presentation in the read mode
using var pres = new Presentation("helloWorld.pptx");

// get number of Slide Masters in the presentation
var slideMastersCount = pres.SlideMasters.Count;

// get first Slide Master
var slideMaster = pres.SlideMasters[0];

// get number of shapes on the Slide Master
var masterShapesCount = slideMaster.Shapes.Count;
```

## Update theme

```c#
using var pres = new Presentation("some.pptx");
var theme = pres.SlideMasters[0].Theme;

// set green color for Accent 1        
theme.ColorScheme.Accent1 = "00FF00";

theme.FontScheme.BodyLatinFont = "Calibri";

pres.Save();
```

# Shapes
## Add shape

```C#
using var pres = new Presentation();
var shapes = pres.Slides[0].Shapes;

shapes.AddRectangle(x:50, y:60, width:100, heght:70);
```