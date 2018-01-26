# Data Transformation
## Working with Date and Time
* Left adjusted data is an indication of text/string format
* Try wrapping the following formula is VB script to delete and add columns to make the conversion. 
* Alternative, if PowerQuery is available, it may be able to do all that as well. 

=LEFT(date,10) + MID(date,12,8) ##"date" is your string cell

* This formula parses out separate sections from a timestamp to get them recognized as time values, and then recombines them. 
* It is hard to understand why this is not possible more directly, but meh. 
* The following site explains the procedure and provides a method if you want to parse only parts of string. 
* https://exceljet.net/formula/convert-date-string-to-date-time 

