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