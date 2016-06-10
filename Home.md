IPAddressFx is a Microsoft Excel plug-in that adds functions for working with IP addressing.  Make Excel do a ping sweep or a port scan!

# Installation and COM Registration

* Install .NET CLR 4.0, if it is not already on your system.
* Copy the DLL to a folder somewhere on the system that is accessible to your user profile.  Your downloads folder may be an expedient location, or a subfolder under there.
* Right-click on the file, choose Properties.  Click the "Unblock" button at the bottom of the page.
* Find cmd.exe on the system.  Right-click on the file, and "Run as Administrator".
* Enter the following:

    'CD c:\windows\Microsoft.NET\Framework64\v4.0*<br />
    regasm <full-path-to-dll> /codebase'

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

Help for the functions within Excel is not available, so help is available below.

**ConvertBitlenToMask4(Bitlen)**<br />
Given a VLSM bit length (the "nn" in ww.xx.yy.zz/nn), returns the full network mask.<br />
Bitlen: Bit length, between 0 and 32<br />
Returns: Network mask in dotted-quad format<br />

**ConvertMaskToBitlen(Bitmask)**<br />
Given a network mask in dotted-quad format, returns the bit length of the mask (for VLSM-style notation - the "nn" in ww.xx.yy.zz/nn).<br />
Bitmask: Network mask in dotted-quad format<br />
Returns: Bit length<br />

**GetHostAddresses(Hostname)**<br />
Given a DNS name, attempts to resolve the hostname to one or more IP addresses.<br />
Hostname: Hostname to look up<br />
Returns: A list of IP addresses<br />

**GetHostName(Address)**<br />
Given an IP address, attempts to resolve the address to a hostname. <br />
Address: IP address to look up<br />
Returns: Hostname associated with the IP in reverse DNS<br />

**Inet_aton(Address)**<br />
The Excel analogue of the traditional C function "inet_aton". Converts a dotted-quad IP address to a numeral. Useful for sorting.<br />
Address: IP address in dotted-quad format<br />
Returns: IP address in numerical format<br />

**Inet_ntoa(Address)**<br />
The Excel analogue of the traditional C function "inet_ntoa". Converts a numerical IP address to a dotted-quad.<br />
Address: IP address in numerical format<br />
Returns: IP address in dotted-quad format<br />

**IPAndNetmask4ToCIDRHost(Address, Bitmask)**<br />
Converts an IP address string and a netmask to VLSM slash-style notation (ww.xx.yy.zz/nn).<br />
Address: IP address<br />
Bitmask: Network mask<br />
Returns: IP address in VLSM slash-style notation<br />

**IPAndNetmask4ToCIDRNetwork(Address, Bitmask)**<br />
Takes an IP address string and a netmask string, and returns the VLSM notation for the network block where the IP address resides.<br />
Address: IP address in dotted-quad format<br />
Bitmask: Network mask in dotted-quad format<br />
Returns: Network block, in VLSM slash-style notation<br />

**IPAndNetmask4ToNetwork(Address, Bitmask)**<br />
Given an IP address and a network mask, returns the network block to which the IP belongs.<br />
Address: IP address in dotted-quad format<br />
Bitmask: Network mask in dotted-quad format<br />
Returns: IP address of the network block in dotted-quad format<br />

**IsInSameNetwork4(Address1, Address2, Netmask)**<br />
Given an IP address and a network specification, returns a boolean indicating whether the single IP address exists within the network.<br />
Address1: First IP address to test<br />
Address2: Second IP address to test (can be a network block in VLSM slash-style notation)<br />
Netmask: Netmask (required if the network block is not in VLSM format)<br />
Returns: True if the IP's are in the same network, False if they are not<br />

**Ping(Address, NumPings, Timeout)**<br />
Given a single IP address, pings the target. Returns status in the cell.<br />
Address: IP address to ping, in dotted-quad format<br />
NumPings (optional): Number of times to ping the target (default 3)<br />
Timeout (optional): Length of time to wait for reply, in milliseconds (default 1000ms)<br />
Returns: Short line describing results<br />

**Summarize4(AddrRange)**<br />
Given a range of dotted-quad IP addresses, finds a single subnet that encapsulates all of the addresses listed.<br />
AddrRange: Range of IP addresses in dotted-quad format<br />
Returns: Network block, in VLSM slash-style format<br />

**TCPConnect(Address, Port, Timeout)**<br />
Attempts a TCP connection to the given IP address and port.<br />
Address: IP address of the target<br />
Port: Target TCP port<br />
Timeout (optional): Timeout in milliseconds. (Defaults to 3000ms.)<br />