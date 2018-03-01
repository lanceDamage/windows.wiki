## A. Current machine: 
* Listening ports: netstat -a
* Ensure logging allowed: winrm quickconfig
* Check for patches or other system details, such as external IPs: systeminfo | findstr /i "_string_"

## B. Network:
* ipconfig /all
* tracert ''Good for IP to fully qualified DNS Name
* nslookup [fully qualified DNS name] ''Good for going from fully qualified DNS name to IP addresses

## C. User:
net user [user name]


## D. Sysinternals:
### 1. Setup
Run cmd as admin. 
Must download, place in program files, then update path variable.
### 2. Run
whois: moderately helpful. 



