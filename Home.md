# Examples

## Text

```c#
// open presentation and get first slide
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: true);
var slide = pres.Slides.First();

// get text holder auto shape
var autoShape = (IAutoShape)slide.Shapes.First(sp => sp is IAutoShape);

// update text of shape
autoShape.TextBox.Text = "A new shape text";

// change text for a certain paragraph
var paragraph = autoShape.TextBox.Paragraphs[1];
paragraph.Text = "A new text for second paragraph";

// get font name and size
var paragraphPortion = autoShape.TextBox.Paragraphs.First().Portions.First();
Console.WriteLine($"Font name: {paragraphPortion.Font.Name}");
Console.WriteLine($"Font size: {paragraphPortion.Font.Size}");

// set bold font
paragraphPortion.Font.IsBold = true;

// get font ARGB color
var fontColor = paragraphPortion.Font.ColorFormat.Color;

pres.Save();
```

## Picture

```c#
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: true);

// get picture shape
var picture = pres.Slides[0].Shapes.OfType<IPicture>().First();

// change image
picture.Image.SetImage("new-image.png");

// save changes
pres.Save();
```

## Table

### Table properties

```c#
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: false);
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
using var pres = SCPresentation.Open("helloWorld.pptx", true);
var slide = pres.Slides.First();
var table = (ITable)slide.Shapes.First(sp => sp is ITable);

// merge cells
table.MergeCells(table[0,0], table[0, 1]);

// Save changes
pres.Save();
```

## Chart

```c#
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: true);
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

## Slide collection
```c#
// remove first slide
using var pres = SCPresentation.Open("test.pptx", true);
var removingSlide = pres.Slides.First();
pres.Slides.Remove(removingSlide);

// move second slide to the first position
pres.Slides[1].Number = 1;

// copy slide to another presentation
using var source = SCPresentation.Open("source.pptx", true);
using var dest = SCPresentation.Open("dest.pptx", true);
var copyingSlide = pres.Slides[1];
dest.Slides.Add(copyingSlide);

// save presentation changes
pres.Save();
```

## Audio

```c#
// add audio shape
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: true);                
var shapes = pres.Slides[0].Shapes;
using var audioStream = File.OpenRead("audio.mp3");
var addedAudio = shapes.AddNewAudio(xPixel: 300, yPixels: 100, audioStream);

pres.Save();
pres.Close();  
```

## Slide Master

```c#
// open presentation in the read mode
using var pres = SCPresentation.Open("helloWorld.pptx", isEditable: false);

// get number of Slide Masters in the presentation
var slideMastersCount = pres.SlideMasters.Count;

// get first Slide Master
var slideMaster = pres.SlideMasters[0];

// get number of shapes on the Slide Master
var masterShapesCount = slideMaster.Shapes.Count;
```