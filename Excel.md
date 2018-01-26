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
* Requirement: I need to peel off times as separated values so that the embedded date data is not there. Otherwise, Excel will show multiple days. The easiest way to do this is as a string. Maybe I'm converting the string to a date too soon. Maybe I need all info in data and string format so that I can work with it as I need to in each case. 
* Approach one: Rely on changing format to work with either date or time and delay string-to-date conversion so that I can peel out the adjusted PCT time. Ensured column K was moved from Date to General format. This did not apparently change anything. This allowed me to isolate the time from the original timestamp using =MID(date,12,8). I put that formula in cells that were already in "Time" format. Ofcourse, these were still in Universal time. 

* Now for the time zone adjustment...maybe in the formula itself =(MID(date,12,8)) - 8/24. This worked ok....except for cases where the adjustment to PCT caused the time to go to the previous day. 

* I feel a gnarly ifthen statement coming on. First, I must add a new column to isolate the Zulu time, because that will be important later. I created that column, with date and time showing, so that I could confirm that it was all in one day, then moved it over to the pacTimeSolo column. 

=IF((Test),(TRUE),(FALSE))

=IF((Hours become negative),(Do a calculation that will get the hours from the previous day),(Otherwise, just get the positive hours))

=IF((((MID(timestampString,12,8))-8/24)<0),(24-(8 - (MID(timestampString,12,8)))),((MID(timestampString,12,8))-8/24))

* Results: That did not work. The data in the table looked ok, but the graph was terrible. There were all zeros in time format on the x-axis. There were 10 of those. Then, all the data was grouped around the 1st and the 9th sets of zeros.

* Continue Approach One: Isolate the two columns with the data I need for this specific chart, then do the sorting on that time column, not worrying about what that re-order would have done to the entire rest of the data set. 1) Create new worksheet 2) Change format of Column A to Time, 24hrs 3) Make sure to paste pacTimeSolo as 'Paste Values' 4) Copy pacTimeSolo and eventID2 into new worksheet 5) Change the data type of pacTimeSolo to 'Time" 6)Sort pacTimeSolo from least to greatest 7) Create new chart from there. 

* Results: That did not work. The data sill looks as described above, except that instead of all 0s, there is now 12;00:00 AM in all 10 of the columns.  

* Continue Approach One: Perhaps the AM/PM is throwing things off. I thought we were working in 24hrs but that is not the case looking at the data. This may be causing it to see multiple days. 

* Results: Changing to 24hr time did not help.

* Conclusions: There must still be some date data stored in my "Isolated" time data. 
* Test: Positive. I returned to the main data table, changed the format to date, and multiple dates showed up instead of just one. 
* Conclusions: I must improve my time isolation process. 

* Approach 2: Try using the Split cells function to separate date from time (Subtrt). For the date column (pacDateSC) I used the =INT(timeCell) formulat. Then I had one column with the date and time, and one column with just the date, and a third column that was blank. For the third column, I simply subtracted the second column from the first: =[@pacDateTime-[@pacDateSC]. I then changed the format to 24 hour Time. A day was still embedded, but as I looked at it, the date was just one, not multiple. Let's try this in a graph. 

* Results: Partial success! Followed the steps for sorting columns in a new worksheet. Now I have data from 0-24 and readings spread out. A couple problems though. All readying are between 16:00 and midnight. Second, there is a partial next day on the x-axis, but no data. For the first issue, this is too tempting not to be considered a time zone issue. the difference between 16 and 24 is 8 of course, corresponding to an 8-hour day. Could it be that just because my original timestamps say (z), they are actually set to the local time zone already due to a system setting. That would mean I've done a lot of work for nothing!

* Test: What is the distribution of time for these results when I do not make a time zone adjustment?
* Results: The first issue was a mistake on my part. I brought over the wrong data. 
* Further Results: Success! I wish I could share, but we are talking about work data. Imagine a nice little scatter plot illustrating the average pattern of system log events over a day. 







