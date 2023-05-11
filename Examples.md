## Text

```c#
// open presentation and get first slide
using var pres = SCPresentation.Open("helloWorld.pptx");
var slide = pres.Slides.First();

// get text holder auto shape
var autoShape = (IAutoShape)slide.Shapes.First(sp => sp is IAutoShape);

// update text of shape
autoShape.TextFrame.Text = "A new shape text";

// change text for a certain paragraph
var paragraph = autoShape.TextFrame.Paragraphs[1];
paragraph.Text = "A new text for second paragraph";

// get font name and size
var paragraphPortion = autoShape.TextFrame.Paragraphs.First().Portions.First();
Console.WriteLine($"Font name: {paragraphPortion.Font.LatinName}");
Console.WriteLine($"Font size: {paragraphPortion.Font.Size}");

// set bold font
paragraphPortion.Font.IsBold = true;

// get font ARGB color
var fontColor = paragraphPortion.Font.ColorFormat.ColorHex;

pres.Save();
```

### Text Margins

```c#
using var pres = SCPresentation.Open("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName<IAutoShape>("AutoShape 1");
var textFrame = shape.TextFrame!;

var leftMargin = textFrame.LeftMargin;
var topMargin = textFrame.TopMargin;
```

### Autofit

```c#
using var pres = SCPresentation.Open("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName<IAutoShape>("AutoShape 1");
var textFrame = shape.TextFrame!;

textFrame.AutofitType = SCAutofitType.Resize;

pres.Save();
```

### Alignment and Hyperlink

```c#
using var pres = SCPresentation.Open(@"text.pptx");
var autoShape = pres.Slides[0].Shapes.GetByName<IAutoShape>("TextBox 1");
var paragraph = autoShape.TextFrame.Paragraphs[0];

// get alignment
var alignment = paragraph.Alignment;

// update alignment
paragraph.Alignment = SCTextAlignment.Center;

// add/update Hyperlink
paragraph.Portions[0].Hyperlink = "https://github.com/ShapeCrawler/ShapeCrawler";
```

### Add/Update Paragraph Bullet

```c#
using var pres = SCPresentation.Open("text.pptx");
var textBox = pres.Slides[0].Shapes.GetByName<IAutoShape>("TextBox 1");
var bullet = textBox.TextFrame!.Paragraphs[0].Bullet;

bullet.Type = SCBulletType.Character;
bullet.Character = "*";
bullet.Size = 100;
bullet.FontName = "Arial";

pres.Save();
```
### Replace text

Replace all text on the first slide:

```c#
using var pres = SCPresentation.Open("some.pptx");
var textFrames = pres.Slides[0].GetAllTextFrames();

foreach (var textFrame in textFrames)
{
    textFrame.Text = "some text";
}

pres.Save();
```

### Highlight Text
```c#
using var pres = SCPresentation.Open("some.pptx");
var textBox = pres.Slides[0].Shapes.GetByName<IAutoShape>("TextBox 1");
var textPortion = textBox.TextFrame!.Paragraphs[0].Portions[0];

// Set predefined color
textPortion.TextHighlightColor = SCColor.Black;

// Set color by its hexadecimal code
var greenColor = SCColor.FromHex("00ff00");
textPortion.TextHighlightColor = greenColor;

pres.Save();
```

## Picture

```c#
using var pres = SCPresentation.Open("picture.pptx");

// get picture shape
var picture = pres.Slides[0].Shapes.GetByName<IPicture>("Picture 1");

// change image
picture.Image.SetImage("new-image.png");

// get MIME type of image, eg. "image/png"
var mimeType = picture.Image.MIME;

pres.Save();
```

## Table

### Create table
```c#
using var pres = SCPresentation.Open("some-pptx");
var shapeCollection = pres.Slides[0].Shapes;

var table = shapeCollection.AddTable(x: 50, y: 100, columnsCount: 3, rowsCount: 2);
var cell = table[0, 0];
cell.TextFrame.Text = "Hi, Table!";

pres.Save();
```

### Table properties

```c#
using var pres = SCPresentation.Open("helloWorld.pptx");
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

### Merge cells

```c#
using var pres = SCPresentation.Open("helloWorld.pptx");
var slide = pres.Slides.First();
var table = (ITable)slide.Shapes.First(sp => sp is ITable);

// merge cells
table.MergeCells(table[0,0], table[0, 1]);

// Save changes
pres.Save();
```

### Remove Row by Index

```c#
using var pres = SCPresentation.Open("table.pptx");
var slide = pres.Slides[0];
var table = slide.Shapes.GetByName<ITable>("Table 1");

table.Rows.RemoveAt(0);

pres.Save();
```

## Chart

### Chart Properties

```c#
using var pres = SCPresentation.Open("helloWorld.pptx");
var slide = pres.Slides.First();

// get chart
var chart = (IChart)slide.Shapes.First(sp => sp is IChart);

// print chart title
if (chart.HasTitle)
{
    Console.WriteLine(chart.Title);
}

if (chart.Type == SCChartType.BarChart)
{
    Console.WriteLine("Chart type is BarChart");
}

// update category
chart.Categories[0].Name = "Price";
```

### Update Series value

```c#
using var pres = SCPresentation.Open("test.pptx");
var chart = pres.Slides[0].Shapes.GetByName<IChart>("Chart 1");
var point = chart.SeriesCollection[0].Points[0];
point.Value = 10;
```

### Remove Series

```c#
using var pres = SCPresentation.Open("some-pres.pptx");
var chart = pres.Slides[0].Shapes.GetByName<IChart>("Chart 1");

chart.SeriesCollection.RemoveAt(0);
```

## Color

### Set Shape Fill

```C#
using var pres = SCPresentation.Open("some.pptx");
var shape = pres.Slides[0].Shapes.GetByName<IAutoShape>("AutoShape 1");
var shapeFill = shape.Fill;
var greenHex = "00FF00";

shapeFill.SetColor(greenHex);
```

## Slide collection

```c#
// remove first slide
using var pres = SCPresentation.Open("test.pptx");
var removingSlide = pres.Slides.First();
pres.Slides.Remove(removingSlide);

// move second slide to the first position
pres.Slides[1].Number = 1;

// copy slide to another presentation
using var source = SCPresentation.Open("source.pptx");
using var dest = SCPresentation.Open("dest.pptx");
var copyingSlide = pres.Slides[1];
dest.Slides.Add(copyingSlide);

// save presentation changes
pres.Save();
```

### Copy slide

```c#
using var source = SCPresentation.Open("source.pptx");
using var target = SCPresentation.Open("target.pptx");

var copyingSlide = source.Slides[0];
target.Slides.Add(copyingSlide);
```

## Line

### Add Line

```c#
using var pres = SCPresentation.Open("some.pptx");
var shapes = pres.Slides[0].Shapes;

shapes.AddLine(startPointX: 100, startPointY: 50, endPointX: 100, endPointY: 50);

pres.Save();
```

## Audio

```c#
// add audio shape
using var pres = SCPresentation.Open("audio.pptx");
var shapes = pres.Slides[0].Shapes;
using var audioStream = File.OpenRead("audio.mp3");
var addedAudio = shapes.AddNewAudio(xPixel: 300, yPixels: 100, audioStream);
pres.Save();

// get byte content
var audioBytes = addedAudio.BinaryData;
```

## Slide

```c#
using var pres = SCPresentation.Open("slide.pptx");
var slide = pres.Slides[0];

// get bytes of background
var bytes = slide.Background.BinaryData;
```

## Slide Master

```c#
// open presentation in the read mode
using var pres = SCPresentation.Open("helloWorld.pptx");

// get number of Slide Masters in the presentation
var slideMastersCount = pres.SlideMasters.Count;

// get first Slide Master
var slideMaster = pres.SlideMasters[0];

// get number of shapes on the Slide Master
var masterShapesCount = slideMaster.Shapes.Count;
```

### Update theme

```c#
using var pres = SCPresentation.Open("some.pptx");
var theme = pres.SlideMasters[0].Theme;

// set green color for Accent 1        
theme.ColorScheme.Accent1 = "00FF00";

theme.FontScheme.BodyLatinFont = "Calibri";

pres.Save();
```