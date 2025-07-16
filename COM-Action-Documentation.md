# Introduction
The COM Framework is a Keyword Driven Framework built on Selenium which operates on the basic principle of Action Automation - 

Perform an **"Action"** on an **"Object"** ( identified by _ObjectIDType_ + _ObjectID_ ) with some **"Data"**

The table below lists the "Actions" supported in the Framework which should be used to author the scripts in the Spreadsheet.

# Action Documentation

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/raghu_kr/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/raghu_kr/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">

<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:0in 0in 0in 0in;
	mso-header-margin:0in;
	mso-footer-margin:0in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:10.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Arial;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl63
	{color:windowtext;
	font-weight:700;
	font-family:Arial, sans-serif;
	mso-font-charset:0;
	vertical-align:top;
	border:.5pt solid black;
	background:#CCCCCC;
	mso-pattern:#CCCCCC none;
	white-space:normal;}
.xl64
	{color:windowtext;
	font-weight:700;
	font-family:Arial, sans-serif;
	mso-font-charset:0;
	vertical-align:top;
	border:.5pt solid black;
	white-space:normal;}
.xl65
	{color:windowtext;
	font-family:Arial, sans-serif;
	mso-font-charset:0;
	vertical-align:top;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:windowtext;
	font-weight:700;
	font-family:Arial, sans-serif;
	mso-font-charset:0;
	vertical-align:top;
	white-space:normal;}
-->

</head>

<body link="#0563C1" vlink="#954F72">


Action | Description | Object   identifier type | Object   identifier | Testdata
-- | -- | -- | -- | --
AlertBoxTextCheckpoint | This   is to check whether the alert text is displaying correctly or not | NA | NA | Alert   text which you want to compare
AlertMessage | This   is used to accept or decline the alert message | NA | NA | Specify   ACCEPT for clicking on OK button/Specify DECLINE for clicking on the CANCEL   button
AltTextCheck | This   is used to check the alt text value. | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Alt   Text which you want to compare.
BackButton | This   method will navigate user to the last visited page | NA | NA | NA
Button | This   is used to click on the button in any web page | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id |  
Checkbox | This   is used to select a checbox | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id |  
Click | This   is used to click on the link or button in the web page | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
Double Click | This   is used to perform double click on an element | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
EndTime | This   is used to stop the timer | NA | NA | NA
Enter | This   is used to press enter on the web page | NA | NA | NA
IosNativeFlickRight | This   is used for the native IOS applications to flick right only once | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
IosNativeScroll | This   is used to scroll up to the element found in IOS Native applications | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
Link | This   is used to click on the link in any web page | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
ComparingOldValue | This   checkpoint is used to compare the old value and new value | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Value   to compare
ConvertingToSmallLetter | This chekpoint   is used to convert the Uppercase letter to lower case letter | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
DataCheckpoint | Use to check the   Data | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Value   need to check
FillingCreditCard | This function is   used to fill the creditcard field in billing address | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Credit   card value which is ued to fill
CopyText | THis function is   uded to copy a purticular text | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Copying   a text
ListBoxDeselectAll | This   is used to deselect all the selected items in the list box or combo box | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
ListBoxDeSelectByIndex | This   is to deselect an element from the list box or combo box using its index   value which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | index   value of the list box or combo box items
ListBoxDeSelectByValue | This   is used to Deselect an element from the list box or combo box using its value   which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Value   of the list box or combo box items
ListBoxDeSelectByVisibleText | This   is used to Deselect an element from the list box or combo box using its   visible text which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Visibletext   of the list box or combo box items
ListBoxSelectByIndex | This   is to select an element from the list box or combo box using its index value   which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | index   value of the list box or combo box items
ListBoxSelectByValue | This   is used to select an element from the list box or combo box using its value   which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Value   of the list box or combo box items
ListBoxSelectByVisibleText | This   is used to select an element from the list box or combo box using its visible   text which can be found in the DOM | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | visibletext   of the list box or combo box items
Maximize | This   is to maximize the browser window | NA | NA | NA
MouseHover | This   is used to hover the mouse on the particular control | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Webelement   on which you want to hover the mouse
Navigate | This   is to navigate to the particular URL | NA | NA | URL   of the web page
PageCheckpoint | This   checkpoint is used to check whether the page is getting loaded or not | NA | NA | Title   of the page which is taken from the DOM
Refresh | This   is to refresh a page | NA | NA | NA
Resolution | This   is to change the resolution of the web page | NA | NA | Height,width   which you want to open the page
ScrollToElement | This   is used to scroll to the particular element on the web page(only for web   applications) | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Element   to which application need to scroll
SizeAndLocation | This   gives the size and location of the element | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
StartTime | This   is to start the timer | NA | NA | NA
Submit | This   is to submit an element if it is within a form | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | NA
Swipe | This   is for swiping the MyLan app home splash screen (can't be used by other   projects) | NA | NA | NA
TakeScreenshot | This   is used to take the screenshot of the web page | NA | NA | NA
TextBox | This   is to enter text in to the textbox | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Text   to enter in to the text box
TextboxClear | This   is to clear a text box | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id |  
TextboxContentCheckpoint | This   is to compare text displayed mainly in textboxes | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Text   which you want to compare the text which is appearing on the application
TextboxLengthValidation | This   is to check whether the textbox is accepting the particular number of   charachters or not | xpath/css/name/classname/tag/id | corresponding   xpath/css/name/classname/tag/id | Number   of charchters the textbox is accepting, charachter u want to enter aything   between [A-Z]



</body>

</html>
