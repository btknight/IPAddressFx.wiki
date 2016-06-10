IPAddressFx is a Microsoft Excel plug-in that adds functions for working with IP addressing.  Make Excel do a ping sweep or a port scan!

# Installation and COM Registration

* Install .NET CLR 4.0, if it is not already on your system.
* Copy the DLL to a folder somewhere on the system that is accessible to your user profile.  Your downloads folder may be an expedient location, or a subfolder under there.
* Right-click on the file, choose Properties.  Click the "Unblock" button at the bottom of the page.
* Find cmd.exe on the system.  Right-click on the file, and "Run as Administrator".
* Enter the following:
> `CD c:\windows\Microsoft.NET\Framework64\v4.0*
regasm <full-path-to-dll> /codebase`
* The DLL is now registered for COM interop, required for Excel to use the DLL.

### Enable for use in Excel

* Open Excel.
* Go to File ribbon, choose Options, and choose the Add-ins tab.
* Click on "Manage Excel Add-ins".
* Click on the Automation button.
* A long list of COM objects will be displayed.  Find "IPAddressFX.IPAddressFX."
* Click OK.  The functions should now be ready for use in Excel.

### To use functions

* Go to blank cell, click the "Fx" button.
* A pop-up window will describe various categories of functions available.  Select category "IPAddressFX.IPAddressFX" (should be at the bottom of the list).
* Choose your function.

# Function help

Unfortunately, I'm not smart enough to code pop-up help within Excel for these functions. (From what I have read, it is a difficult task to code even basic help.) Help is available below, transcribed from the automatically-generated documentation from Visual Studio.  The source XML file is included also.

**ConvertBitlenToMask4(Bitlen)**
Given a VLSM bit length (the "nn" in ww.xx.yy.zz/nn), returns the full network mask.<br />
Bitlen: Bit length, between 0 and 32
Returns: Network mask in dotted-quad format

**ConvertMaskToBitlen(Bitmask)**
Given a network mask in dotted-quad format, returns the bit length of the mask (for VLSM-style notation - the "nn" in ww.xx.yy.zz/nn).
Bitmask: Network mask in dotted-quad format
Returns: Bit length

**GetHostAddresses(Hostname)**
Given a DNS name, attempts to resolve the hostname to one or more IP addresses.
Hostname: Hostname to look up
Returns: A list of IP addresses

**GetHostName(Address)**
Given an IP address, attempts to resolve the address to a hostname. 
Address: IP address to look up
Returns: Hostname associated with the IP in reverse DNS

**Inet_aton(Address)**
The Excel analogue of the traditional C function "inet_aton". Converts a dotted-quad IP address to a numeral. Useful for sorting.
Address: IP address in dotted-quad format
Returns: IP address in numerical format

**Inet_ntoa(Address)**
The Excel analogue of the traditional C function "inet_ntoa". Converts a numerical IP address to a dotted-quad.
Address: IP address in numerical format
Returns: IP address in dotted-quad format

**IPAndNetmask4ToCIDRHost(Address, Bitmask)**
Converts an IP address string and a netmask to VLSM slash-style notation (ww.xx.yy.zz/nn).
Address: IP address
Bitmask: Network mask
Returns: IP address in VLSM slash-style notation

**IPAndNetmask4ToCIDRNetwork(Address, Bitmask)**
Takes an IP address string and a netmask string, and returns the VLSM notation for the network block where the IP address resides.
Address: IP address in dotted-quad format
Bitmask: Network mask in dotted-quad format
Returns: Network block, in VLSM slash-style notation

**IPAndNetmask4ToNetwork(Address, Bitmask)**
Given an IP address and a network mask, returns the network block to which the IP belongs.
Address: IP address in dotted-quad format
Bitmask: Network mask in dotted-quad format
Returns: IP address of the network block in dotted-quad format

**IsInSameNetwork4(Address1, Address2, Netmask)**
Given an IP address and a network specification, returns a boolean indicating whether the single IP address exists within the network.
Address1: First IP address to test
Address2: Second IP address to test (can be a network block in VLSM slash-style notation)
Netmask: Netmask (required if the network block is not in VLSM format)
Returns: True if the IP's are in the same network, False if they are not

**Ping(Address, NumPings, Timeout)**
Given a single IP address, pings the target. Returns status in the cell.
Address: IP address to ping, in dotted-quad format
NumPings (optional): Number of times to ping the target (default 3)
Timeout (optional): Length of time to wait for reply, in milliseconds (default 1000ms)
Returns: Short line describing results

**Summarize4(AddrRange)**
Given a range of dotted-quad IP addresses, finds a single subnet that encapsulates all of the addresses listed.
AddrRange: Range of IP addresses in dotted-quad format
Returns: Network block, in VLSM slash-style format

**TCPConnect(Address, Port, Timeout)**
Attempts a TCP connection to the given IP address and port.
Address: IP address of the target
Port: Target TCP port
Timeout (optional): Timeout in milliseconds. (Defaults to 3000ms.)
