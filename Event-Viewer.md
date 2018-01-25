# Helpful logs

# References: 
## 1. https://msdn.microsoft.com/en-us/library/cc875806.aspx?f=255&MSPPError=-2147217396
## 2. https://www.petri.com/how-to-create-custom-views-in-windows-server-2012-r2-event-viewer

## A. System: 
Save as XML for exporting to Excel and Python. Pivot on EventID, UserID, and ns1data to get frequency of events.
Look up the top and bottom five events just for good measure. 
"Another security-related event that does not reside in the Security log file is event 12294, which is from the System log file. It is important to add this event to any search, because it can be used to detect attack attempts against the Administrator account which does not have a lockout threshold and is therefore a vulnerable and tempting target for any would-be attacker." (1)

Pay special attention to event IDs 528-536 and 540. See table 3 at above link for explanation. 
Also: 
New Process creation (Possible Trojan): 592
File permission changes: 560,567
Password reset events: 627,628,698
Many more in the 500 and 600 range.
Appendix A provides a list of eventIDs to exclude from analysis. 
 
## B. Failed Audit:

## C. Security:
"The Security event log file (SecEvent.evt) resides in the %systemroot%\System32\config directory"
"EventCombMT (multi-threaded) is a component of the Windows Server 2003 Security Guide, which is available at http://go.microsoft.com/fwlink/?LinkId=14845. This tool can parse and collect events from the event logs on multiple computers." (1)

Pretty cool potential for a source of "Normal" behavior for insider threat detection development:
Check out the managementconsole.ext.
Hit File > Add/Remove Snap-in > Select Group Policy Object > Add > Finish > Explore Policies in the tree, but
Computer/User > Windows Settings > Security Settings > Local Policies > Audit Policy > Now, we can audit whatever we want. 
We could audit the normal, aka "Success" and failure of access to certain file objects, etc. 


## D. Warning: 
### Basic
Attach Task To This Custom View
Action: 
Display a message: Designate Event ID types. 
Send an email: Requires SMTP server information. Designate Event ID types it is referring to. 
I made no changes to General Security Properties, but the options here look interesting. 

## E. Application: 