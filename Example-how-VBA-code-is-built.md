The VBA code is built from the leaves (like AddShape) up to the trunk (Application).

Scenario: the user has added 2 shapes to the first slide, then added a slide with one shape.
```
---------------------- first shape of first slide
1    .AddShape(...)
---------------------- second shape of first slide
1    .AddShape(...)  
2    .AddShape(...)
---------------------- shapes of first slide
1    With .Shapes
2-3  (same as previous 1-2)
4    End With
---------------------- first slide
1    With .Item(1).Shapes
2-4  (same as previous 2-4)
---------------------- first shape of new slide
1-4  (same as previous 1-4)
5    .AddShape(...)
--------------------- new slide
1-4  (same as previous 1-4)
5    .AddSlide(...).AddShape(...)
----------------------
1    With .Slides
2-6  (same as previous 1-5)
7    End With
----------------------
1    With .Item(1).Slides
2-7  (same as previous 2-7)
----------------------
1    With Presentations.Item(1).Slides
2-7  (same as previous 2-7)
```
Final code:
```
1    With Presentations.Item(1).Slides
2        With .Item(1).Shapes
3            .AddShape(...)
4            .AddShape(...)
5        End With
6        .AddSlide(...).AddShape(...)
7    End With
```
