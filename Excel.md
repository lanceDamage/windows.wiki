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

### Math and Date/Time
## Time zone adjustment
* Time conversion issues: The problem is that I need to make a time zone offset but I can't really make that adjustment in Excel on the original timestamp because that data is currently in string format. 
* Here are the steps: 1) Create new dateTime column using '=LEFT(K2,10) + MID(K2,12,8)' on a universal time stamp 2) create a new column called pacDateTime and populate it using '=[@dateTime]-8/24' 3) don't use formulas above to separate out the timestamp because they won't work. Simply copy the pacDateTime cell, but adjust the format so that it is only showing the date. Same for the time. 
* Original time = A1
* Adjusted time = A1 - 8/24
* Universal time is 8 hours ahead of PCT

## Isolating daily time to see average daily behavior
* Use case: I want to see average daily behavior across multiple days
* I'm leaving my trouble shooting notes at the bottom, just to stay real with everyone about how long it takes sometimes to figure out things that should be really simple. 

* Requirement: I need to peel off times as separated values so that the embedded date data is not there. Otherwise, Excel will show multiple days. The easiest way to do this is as a string. Maybe I'm converting the string to a date too soon. Maybe I need all info in data and string format so that I can work with it as I need to in each case. 

Approach:
* Try using some function to split the date/time data to separate date from time (columns will be named with Subtrt sufix). 
* Resource chosen:https://www.extendoffice.com/documents/excel/2758-excel-split-date-and-time.html
* Create a new column called dateTime2 that will just retrieve data and time from the timestamp date: =LEFT(K2,10) + MID(K2,12,8)

* Alter dateTime2 so that it reflects the current time zone. 
* Time zone adjustment: =(MID(date,12,8)) - 8/24. 

* Time zone deep dive only if errors: If I run into an issue where negative numbers are being created when times get pushed back to a previous day, think about the following approach to time zones using an IF statement. 
* First, I must add a new column to isolate the Zulu time, because that will be important later. I created that column, with date and time showing, so that I could confirm that it was all in one day, then moved it over to the pacTimeSolo column. 
* IF statement development
=IF((Test),(TRUE),(FALSE))
=IF((Hours become negative),(Do a calculation that will get the hours from the previous day),(Otherwise, just get the positive hours))
=IF((((MID(timestampString,12,8))-8/24)<0),(24-(8 - (MID(timestampString,12,8)))),((MID(timestampString,12,8))-8/24))

* After time zone adjustment continue to isolate time data.

* Create two new columns. The first should be named pacDateSubtrt and the second pacTimeSubtrt. 
* Now working with three columns. 
* 1) For the new date column (pacDateSubtrt), use the following formula: =INT(dateTime2).
* 2) At this point I should have one column with the date and time (dateTime2) and one column with just the date(pacDateSubstrt). 
* I should also have a third column that is blank (pacTimeSubtrt). 
* 3) To populate the third column with data, subtract the second column from the first: =[@pacDateTime-[@pacDateSC]. 
* Change the format of pacTimeSubtrt to 24 hour Time. 
* If you change the format, you will see a day is still embedded. It should be just one day though. 
* For graphing, transfer relevant data to separate worksheet using the following steps: 
1) Create new worksheet 
2) Change format of Column A to Time, 24hrs 
3) Make sure to paste pacTimeSolo as 'Paste Values' 
4) Copy pacTimeSolo and eventID2 into new worksheet 
5) Change the data type of pacTimeSolo to 'Time" 
6)Sort pacTimeSolo from least to greatest 
7) Create new chart from there. 
* Choose a scatter plot graph with low opacity markers so that areas with many stacked results will show up as darker. 
* Move graph to a separate worksheet.  
* Results: Success! there should be a scatter chart illustrating average distribution of different System Log Event IDs over a day for all days in the log. 

BREAK

* Just to show my work, this is all the troubleshooting this exercise required. 

* Approach 1: Rely on changing format to work with either date or time. Ensured column K was moved from Date to General format. This did not apparently change anything. This allowed me to isolate the time from the original timestamp using =MID(date,12,8). I put that formula in cells that were already in "Time" format. Ofcourse, these were still in Universal time. 

* Now for the time zone adjustment...maybe in the formula itself =(MID(date,12,8)) - 8/24. This worked ok....
!!!!except for cases where the adjustment to PCT caused the time to go to the previous day. 
* I feel a gnarly ifthen statement coming on. First, I must add a new column to isolate the Zulu time, because that will be important later. I created that column, with date and time showing, so that I could confirm that it was all in one day, then moved it over to the pacTimeSolo column. 
* IF statement development
=IF((Test),(TRUE),(FALSE))
=IF((Hours become negative),(Do a calculation that will get the hours from the previous day),(Otherwise, just get the positive hours))
=IF((((MID(timestampString,12,8))-8/24)<0),(24-(8 - (MID(timestampString,12,8)))),((MID(timestampString,12,8))-8/24))

* Results: Time zone adjustment worked! Graphing did not work. The data in the table looked ok, but the graph was terrible. There were all zeros in time format on the x-axis. There were 10 of those. Then, all the data was grouped around the 1st and the 9th sets of zeros.

* Continue Approach 1: Isolate the two columns with the data I need for this specific chart, then do the sorting on that time column, not worrying about what that re-order would have done to the entire rest of the data set. 

*These general steps for transferring time data worked in all approaches. 
1) Create new worksheet 2) Change format of Column A to Time, 24hrs 3) Make sure to paste pacTimeSolo as 'Paste Values' 4) Copy pacTimeSolo and eventID2 into new worksheet 5) Change the data type of pacTimeSolo to 'Time" 6)Sort pacTimeSolo from least to greatest 7) Create new chart from there. 

* Results: That did not work. The data sill looks as described above, except that instead of all 0s, there is now 12;00:00 AM in all 10 of the columns.  

* Continue Approach 1: Perhaps the AM/PM is throwing things off. I thought we were working in 24hrs but that is not the case looking at the data. This may be causing it to see multiple days. 

* Results: Changing to 24hr time did not help.

* Conclusions: There must still be some date data stored in my "Isolated" time data. 
* Test: Positive. I returned to the main data table, changed the format to date, and multiple dates showed up instead of just one. 
* Conclusions: I must improve my time isolation process. 

* Approach 2: Try using some other function to split the date/time data to separate date from time (Subtrt). 
* Approach chosen:https://www.extendoffice.com/documents/excel/2758-excel-split-date-and-time.html
* 1) For the date column (pacDateSC) I used the =INT(timeCell) formula. 
* 2) Then I had one column with the date and time, and one column with just the date, and a third column that was blank. 
* 3) For the third column, I simply subtracted the second column from the first: =[@pacDateTime-[@pacDateSC]. I then changed the format to 24 hour Time. A day was still embedded, but as I looked at it, the date was just one, not multiple. Let's try this in a graph. 

* Results: Partial success! Followed the steps for sorting columns in a new worksheet. Now I have data from 0-24 and readings spread out. 
* Two follow-on issues: 1) All readying are between 16:00 and midnight, and 2) There is a partial next day on the x-axis, but no data. 
* For the first issue, this is too tempting not to be considered a time zone issue. the difference between 16 and 24 is 8 of course, corresponding to an 8-hour day. Could it be that just because my original timestamps say (z), they are actually set to the local time zone already due to a system setting. That would mean I've done a lot of work for nothing!
* Results: The first issue was a mistake on my part. I brought over the wrong data. 

* Further Results: Success! I wish I could share, but we are talking about work data. Imagine a nice little scatter plot illustrating the average pattern of system log events over a day. 







