# Original system requirement (2018)

## Columns
*	Column is made up of multiple parts
	*	Element – 18 mm max. Contains the legend element (unit box, blob, wave, etc.)
	*	Gap – 3 mm. The gap between the legend element and the description
	*	Description – 99 mm max. Contains the legend description of the element.
	*	Left Bracket – 8 mm. Optional. Contains brackets and labels to group certain elements.
	*	Right Bracket – 5 mm. Optional. Contains brackets for correlated legend elements.
	*	Correlation – 120 mm. Optional. Contains a correlated Element+Gap+Description.
*	Standard column width will be Element+Gap+Description = 120 mm.
*	If MLT contains LeftBrackets add 8 mm to column width.
*	If MLT contains RightBrackets and Correlations then add 125 mm for each level of correlation.
*	Column height will be a user defined input.

## Headings
*	Four levels of headings exist.
	*	Level 1 – No indent. Left justified on the left edge of the element portion of a column
	*	Level 2 – 9 mm indent. Left justified at the horizontal center of the element portion of a column
	*	Level 3 – 21 mm indent. Left justified at the left edge of the description portion of a column
	*	Level 4 – 70.5 mm indent. Centered on the description portion of a column
*	If a Heading also has a description then concatenate the heading and description together, separated by a colon and space (eg. Heading: Description)


## Descriptions
*	Left justified on description portion of column and has a max. width of 99 mm.
*	For Unit_Box, Unit_Split, Unit_Line, and Overlay elements
	*	If a description is less than 10 mm in height then it will be centered on the height of the element
	*	If a description is more than 10 mm in height then it will be aligned with the top of the element. The next element will then be positioned 2.0 mm from the bottom of the description 
*	If a description exists with a heading, then concatenate the heading and description together, separated by a colon and space (eg. Heading: Description)


## Notes
*	Center justified on standard column portions only (120 mm) and has a max. width of 120 mm.

