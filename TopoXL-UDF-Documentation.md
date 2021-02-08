## General Notes
- The definitions, notations and concepts used by this library should be understood in the context of this library only.
- A point represents a location is defined by coordinates XY(Z), where X is the *abscissa* and Y is the *ordinate* 
- An *Excel Array* is defined as a list of values. Some functions of this library return *Excel Arrays*. These functions should be used as *Array Formula* (*Ctrl + Shift + Enter*)


## Centerline Functions
### Terms and Concepts
A *Centerline*  is an imaginary line along the center of a road, railway, culvert, etc. It's made of one or more geometry elements of the following types: line segment, circular arc, Cornu/Euler spiral.

A geometry element has a starting point and an ending point defined which relate to the start and end of its geometry.

The *measure* of a point along a geometry element is the distance to the point measured from the start point (or the end point if the element is defined as *reversed*).

The *offset* of a point along a geometry element is the perpendicular distance between the point and the element. Offset values are negative if the points are on the left hand side (LHS) along the geometry element and positive if they are on the right hand side (RHS).

The geometry element, measure, offset and their properties are shown in the figure below.
![](https://github.com/pastevalue/topoXL/blob/master/docs/udf_cl/geom_elem.png)


### Summary
*Centerline* referencing functions of this library deal with three scenarios:

- for a given *centerline* and *Point*, calculate the *measure* and the *offset*
- for a given *centerline*, *measure* and *offset*, calculate the *Point*
- for a given *centerline* and coordinate (X/Y), calculate the other coordinate (Y/X)

*Centerline* referencing functions work only if a *centerline* object has been successfully initialized prior to the function call (see [Initialize Centerline Objects](###Initialize Centerline Objects)).

### Initialize Centerline Objects
A *Centerline* object can be initialized from an *Excel table object*/VBA ListObject (not *Excel data range*). The initialisation is done when the workbook is opened (triggered by the workbook open event).

#### Initialisation Table Description
Each row of the table represents a *centerline* element.

The table must meet the following requirements:

- table name starts with *tblCL*
- the table header must include *GeomType*, *InitType*, *Reversed* and *Measure* columns. Valid values are required for all of these columns
- the table header must include the columns relevant for the geometry properties definition. Based on the value of  *GeomType*, the following columns and valid values are required:
	+ *LineSegment*: *StartX*, *StartY*, *EndX*, *EndY*
	+ *CircularArc*:
		* *StartX*, *StartY*, *EndX*, *EndY*, *Radius*, *CurveDirection*
		* *StartX*, *StartY*, *CenterX*, *CenterY*, *Length*, *CurveDirection*
	+ *ClothoidArc*: *StartX*, *StartY*, *Length*, *Radius*, *CurveDirection*, StartTheta

The meaning and expected values of each column is detailed below:

- *GeomType* is the *centerline* geometry type. The accepted values are: *LineSegment*, *CircularArc*, *ClothoidArc*;
- *InitType* is an indicator for what geometry properties will be used to initialize the *centerline* element. Based on the *GeomType* attribute, the accepted values are as follows:
	+ *LineSegment*: *SE* (Start - End)
	+ *CircularArc*:
		* *SERD* (Start, End, Radius, Curve direction)
		* *SCLD* (Start, Center, Length, Curve direction)
	+ ClothoidArc: SLRDT (Start, Length, Radius, Curve direction, Start theta)
- *StartX* is the X coordinate of the geometry's start point
- *StartY* is the Y coordinate of the geometry's start point
- *EndX* is the X coordinate of the geometry's end point
- *EndY* is the Y coordinate of the geometry's end point
- *CenterX* is the X coordinate of the geometry's center point
- *CenterY* is the Y coordinate of the geometry's center point
- *Length* is the length of the geometry
- *Radius* is the radius length of the geometry
- *CurveDirection* is the direction of the curve. The accepted values are *CW* (clocwise) and *CCW* (counter-clocwise)
- *StartTheta* is the angle in radians, counter-clocwise measured, measured between the tangent at entrance on a spiral and Ox axis
- *Reversed* is an indicator which defines where the *measure* of a geometry starts from. Accepted values are *TRUE* or *FALSE*. If a *centerline* element is reversed, the *measure* is applied starting from the *end* of the geometry
- *Measure* is a number which indicates the starting value for measuring lengths along geometries

An example of a valid *centerline* input table is provided below.

|GeomType|InitType|StartX|StartY|EndX|EndY|CenterX|CenterY|Length|Radius|CurveDirection|StartTheta|Reversed|Measure
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
|LineSegment|SE|198764.3459|304156.5693|198602.8152|304353.6703|||||||FALSE|115239.0686
|ClothoidArc|SLRDT|198602.8152|304353.6703|||||100.0000|1500.0000|CCW|2.25733470|FALSE|115493.9037
|CircularArc|SERD|198538.5765|304430.3020|198536.2834|304432.9111||||1500.0000|CCW||FALSE|115593.9037


### Functions Help
The *centerline* functions are stored in the *UDF_CL* module. Their names are prefixed with *cl*.
#### clPntByMeasOffset - Centerline Point by Measure and Offset

##### Parameters
- *clName* (text): the name of the reference *centerline* used for computation
- *measure* (number): the *measure* value at which the output point coordinates will be computed
- *offset* (number): the *offset* value at which the output point coordinates will be computed

##### Result

Result type: *Excel Array* – two numbers

Returns the coordinates of the point calculated at the given *measure* and *offset*
##### Errors returned
- *#N/A*: no *centerline* with the name *clName* was found
- *#NUM!*: *measure* value is out of range, that is, the *centerline* has no element such that *start measure <= measure <= end measure*

#### clMeasOffsetOfPnt - Centerline Measure and Offset of Point
##### Parameters
- *clName* (text): the name of the reference *centerline* used for computation
- *X* (number): the X value of the input location
- *Y* (number): the Y value of the input location

##### Result
Result type: *Excel Array* – two numbers

Returns the centerline reference, *measure* and *offset*, of the given coordinates

##### Errors returned
- *#N/A*: no *centerline* with the name *clName* was found
- *#NUM!*: coordinates not covered by the *centerline*, that is, the *centerline* has no element such that a perpendicular from the given coordinates to one of its elements exists

#### clYatX - Centerline Y Value at X Value
##### Parameters
- *clName* (text): the name of the reference *centerline* used for computation
- *X* (number): the X value for which Y value must be computed

##### Result

Result type: number

Returns the Y value computed at the given X value. In the scenario of multiple *centerline* elements which satisfy the condition *Xmin <= X <= Xmax*, the first one found is used for computation.

##### Errors returned
- *#N/A*: no centerline with the name *clName* was found
- *#NUM!*: X value not covered by the *centerline*, that is, the *centerline* has no element such that *Xmin <= X <= Xmax*

#### clXatY - Centerline X Value at Y Value
##### Parameters
- *clName* (text): the name of the reference *centerline* used for computation
- *Y* (number): the Y value for which X value must be computed

##### Result

Result type: number

Returns the X value computed at the given Y value. In the scenario of multiple *centerline* elements which satisfy the condition *Ymin <= Y <= Ymax*, the first one found is used for computation.

##### Errors returned
- *#N/A*: no centerline with the name *clName* was found
- *#NUM!*: Y value not covered by the *centerline*, that is, the *centerline* has no element such that *Ymin <= Y <= Ymax*


## ACAD Script Generator Functions
### Summary
Functions in this category can be used to create *AutoCAD* instructions for either the command line or script files (*.scr* file extension).
The script commands include:

- entities creation: *Point*, *Polyline*, *3D Polyline* and *Text*
- actions: change layer and insert blocks

### Functions Help

The ACAD Script Generator functions are stored in the *UDF_ACADscr* module. Their names are prefixed with *acadScr*.
Because of the carriage return/new line character used with some of the AutoCAD commands, when the output of these functions is copied from a cell within a spreadsheet, Excel adds the " (double quotes symbol) at the start and at the end. This should be removed before usage.

#### acadScrPnt - AutoCAD Script Point

##### Parameters
- *values* (range/array): a list of values representing 2D/3D coordinates

##### Result

Result type: text

Returns a text representing the AutoCAD script for the creation of *Points* with the specified coordinates.

Formula result examples:

```
 point 10,20
 point 10,20,30
```


##### Errors returned
- *#NUM!*: the *values* are not numeric
- *#NUM!*: the *values* range/array doesn't have 2 or 3 columns (2D/3D coordinates)



#### acadScrPLine - AutoCAD Script Polyline

##### Parameters
- *values* (range/array): a list of values representing 2D/3D coordinates

##### Result

Result type: text

Returns a text representing the AutoCAD script for the creation of *(3D) Polylines* with the specified coordinates.

Formula result examples:

```
pline 11,12
21,22
3dpoly 11,12,13
21,22,23
```

##### Errors returned
- *#NUM!*: the *values* are not numeric
- *#NUM!*: the *values* range/array doesn't have 2 or 3 columns (2D/3D coordinates)
- *#NUM!*: the *values* range/array doesn't have at least 2 rows (minimum two points required for a polyline entity)

#### acadScrSText  - AutoCAD Script Single Line Text

##### Parameters
- *values* (range/array): a list of values representing options of the *text* *AutoCAD* command: coordinates 2D/3D, height, rotation angle, text

##### Result

Result type: text

Returns a text representing the AutoCAD script for the creation of *Texts* with the specified options.

Formula result examples:

```
-text 10,20 1 0 Sample
-text 10,20,30 1 0 Sample
```

##### Errors returned
- *#NUM!*: the values in columns 1, 2, 3, 4 (or 5) are not numeric
- *#NUM!*: the *values* range/array doesn't have 5 or 6 columns (2D/3D coordinates)


#### acadScrChngLyr  - AutoCAD Script Change Active Layer

##### Parameters
- *lyr* (text): a layer name

##### Result

Result type: text

Returns a text representing the AutoCAD script for setting/creating a layer

Formula result examples:

```
-layer m test_layer
```

##### Errors returned
- no errors returned

#### acadScrInsBl  - AutoCAD Script Insert Block

##### Parameters
- *values* (range/array): a list of values representing options of the *insert* *AutoCAD* command: block name, coordinates 2D/3D, X scale factor, Y scale factor, rotation angle

##### Result

Result type: text

Returns a text representing the AutoCAD script for the insertion of *Blocks* with the specified options.

Formula result examples:

```
-insert BlockA
10,20
1
1
0
```

##### Errors returned
- *#NUM!*: the values in columns 2, 3, 4, 5, 6 (or 7) are not numeric
- *#NUM!*: the *values* range/array doesn't have 6 or 7 columns (2D/3D coordinates)

## Coordinate Geometry Functions