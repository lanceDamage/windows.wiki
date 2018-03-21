This page is dedicated to recording my trials and efforts with Excel recipes for security data. 


# 1. Performance
* 1/25/2018: Ugh! I'm only using .5 mil lines and I can hardly get anything done.
* Excel 2013, W7, i5, 8GB Ram mostly all usable. Everything is timing out.
* Specify single columns whenever possible.  

# 2. Data Transformation
## Working with Date and Time
### General Notes
* Left-adjusted data is an indication of text/string format.
* Don't try to change this directly, but create a new column using the formula below. 
* Excel doesn't seem to like to work with timestamps. Therefore, separate them into date and time when possible.
* Excel 2013, W7, I5 chip: Excel not recognizing data as time data, UNLESS I arrange the table so that the time data comes first. 
* Try wrapping the following formula is VB script to delete and add columns to make the conversion. 
* Alternative, if PowerQuery is available, it may be able to do all that as well. 
* These formulas parse out separate sections from a timestamp to get them recognized as time values, and then recombines them. 

1. =DATEVALUE(LEFT(B5,10)) ##Extract date
2. =TIMEVALUE(MID(B5,12,8)) ##Extract time
3. =LEFT(date,10) + MID(date,12,8) ##"date" is your string cell

* It is hard to understand why this is not possible more directly, but meh. 
* The following site explains the procedure and provides a method if you want to parse only parts of string. 
* https://exceljet.net/formula/convert-date-string-to-date-time 
* Also useful: https://www.pryor.com/blog/create-a-chart-with-date-or-time-data/
* After columns are created, experiment with line and scatter data for time-based data. Scatter worked well for my Event Viewer data. 

## Time zone adjustment
* Simple time zone adjustment procedure. 
* Original time = A1
* Adjusted time = A1 - 8/24
* Universal time is 8 hours ahead of PCT

## System Logs: Isolating daily time of events to see average daily behavior over many days
* Use case: I want to use the Windows System Log data to see average daily behavior for all days in the log. 

* Requirement: I need to peel off times as separated values so that the embedded date data is not there. Otherwise, Excel will show multiple days in the x-axis. 

* Input: Event Viewer System log data exported in xml format and imported into an Excel 2013 workbook. 

Approach: Try using some function to split the date/time data to separate date from time (columns will be named with Subtrt sufix). 
* Resource chosen:https://www.extendoffice.com/documents/excel/2758-excel-split-date-and-time.html
* Steps
1. Create a new column called dateTime2 that will just retrieve data and time from the timestamp date: =LEFT(K2,10) + MID(K2,12,8)
2. Alter dateTime2 so that it reflects the current time zone. 
3. Time zone adjustment: =(MID(date,12,8)) - 8/24.
* 3.1 DEEP DIVE ONLY. Time zone deep dive only if errors: If I run into an issue where negative numbers are being created when times get pushed back to a previous day, think about the following approach to time zones using an IF statement. 
* 3.1.1 First, I must add a new column to isolate the Zulu time, because that will be important later. I created that column, with date and time showing, so that I could confirm that it was all in one day, then moved it over to the pacTimeSolo column. 
* 3.1.2 IF statement development
=IF((Test),(TRUE),(FALSE))
=IF((Hours become negative),(Do a calculation that will get the hours from the previous day),(Otherwise, just get the positive hours))
=IF((((MID(timestampString,12,8))-8/24)<0),(24-(8 - (MID(timestampString,12,8)))),((MID(timestampString,12,8))-8/24))

4. After time zone adjustment continue to isolate time data.
5. Create two new columns. The first should be named pacDateSubtrt and the second pacTimeSubtrt. 
6. Now working with three columns. 
* 6.1 For the new date column (pacDateSubtrt), use the following formula: =INT(dateTime2).
* 6.2 At this point I should have one column with the date and time (dateTime2) and one column with just the date(pacDateSubstrt). I should also have a third column that is blank (pacTimeSubtrt). 
* 6.3 To populate the third column with data, subtract the second column from the first: =[@pacDateTime-[@pacDateSC]. 
7. Change the format of pacTimeSubtrt to 24 hour Time. 
8. If you change the format, you will see a day is still embedded. It should be just one day though. 
9. For graphing, transfer relevant data to separate worksheet using the following steps: 
* 9.1 Create new worksheet 
* 9.2 Change format of Column A to Time, 24hrs 
* 9.3 Make sure to paste pacTimeSolo as 'Paste Values' 
* 9.4 Copy pacTimeSolo and eventID2 into new worksheet 
* 9.5 Change the data type of pacTimeSolo to 'Time" 
* 9.6 Sort pacTimeSolo from least to greatest 
* 9.7 Create new chart from there. 
10. Choose a scatter plot graph with low opacity markers so that areas with many stacked results will show up as darker. 
11. Move graph to a separate worksheet.  

# 3. CVE Search in a NVD Reference Map Table

**The analytic question:** Which CVEs on a list of CVEs found in a scan have a known exploit?

This data can be acquired using native Excel import tools. For an alternate example using python, see: [here](https://github.com/lanceDamage/pythonRecipes/blob/master/nvdRefMapRead.py) 

## The goals: 
Get NVD exploit data off a table on the NVD website (file1). 
Tidy up the data in file1 in an Excel workbook. 
Use Excel to perform a lookup operation, with lookup values in a file2. 
The lookup values are CVEs. 
If a match is found in both file1 and file2, then find other data in file1 associated with that match. 
The other data that file1 contains is an exploitDB reference number, which would indicate an exploit exists. 

Naturally, this seems like a vlookup problem, but because of the shape of the data, there is a caveat. 
The data table is organized so that there is a one-to many relationships between exploitDB reference number and associated CVEs. This means the CVE's associated with a single exploitDB reference number (the index) are in multiple columns (multiple fields, data features, whatever). 

The problem is that vlookup will only look for values in a single column. I need to take a value from file2, the CVEs I found in my system, and lookup to see if I can find a match for it across multiple columns in file2, the data from the NVD table. 

I considered two solutions: 1) find a way to script turning all the columns into one, or use some function other than vlookup to do the lookup. I went with exploring other options besides vlookup. 

Here is the alternate to vlookup I found. 
 
Keep all CVEs in multiple columns but one array, and then 'count' if the CVE is found in the array. 
For example, **=COUNTIF(expDB!A1:AA9493,'Scan Summary'!B2)>0**

# 4. CVSS to Severity Category Converter

** The analytic question: For a given list of CVSS scores, what are the corresponding severity categories?

This should be a simple IFS function in Excel, but I want to document it so I don't reinvent the wheel every time. I will be using CVSSv2 because it is the type of score found in my dataset. 

Here we are. This combines the IF and AND functions. 

C2 contains CVSSv2 severity scores. 

=IF(AND(C2>0,C2<4),"Low",(IF(AND(C2>=4,C2<7),"Medium",(IF(AND(C2>=7,C2<=10),"High","null")))))

** Further, it may be helpful to change the categories back into numeric values in order to apply an adjustment algorithm. Here is a formula that converts CVSSv2 categories into numeric categories:

D2 in this case refers to the data feature column with the string severity adjustments. 

=IF(D2="High",3,(IF(D2="Medium",2,(IF(D2="Low",1,"null")))))

** Then, if you want to reduce this numeric encoding based on string conditions:

=IF(ISNUMBER(FIND("170.",[column with ip address])),E2-1,E2-2)

** Add this if you want null in there in the case when no CVSS was provided, and also to not allow scores less than 0:

=IF((IF(E3="null","null",(IF(ISNUMBER(FIND("170.",AK3)),E3-1,E3-2))))<0,1,(IF(E3="null","null",(IF(ISNUMBER(FIND("170.",AK3)),E3-1,E3-2)))))

** This formula is handy for looking up CVEs from the NVD exploitDB reference map:

=IFERROR(VLOOKUP(B2,cvewExpl!$A$1:$B$10765,2,FALSE),"Not Found")




