# Changelog

## 0.7.0 - 2026-11-27
- **Column filters**: every column header has a ▾ that opens an Excel-style filter (search, select all, blanks); a blue ▼ marks the filtered columns; filters add up with the search box (same as HybridScope)
- **OBJECT_CONFLICTS** tab: same address with different names, groups with the same members, identical VIPs, same address name with a different value on different firewalls / VDOMs; references of each name (policies src/dst, groups, VIP groups, routes, phase2) and a suggestion (keep the one with most references, replace the others)
- **FIND_NETWORK export**: *Export current tab* on FIND_NETWORK (and *Export* in the planner) writes the plan with notes, the networks found and the reservations (Excel or CSV); *Export XLSX / CSV (all tabs)* also include the plan
- Subnet planner: **note** per subnet (double-click the cell), plans saved in `plans.json` next to the script and reopened with the same network, *Reserve subnets with a note*; selecting a subnet also copies its note into the *Reserve* box
- PUBLIC_IP: the gateway is any next hop of static routes, routing table or SD-WAN members (it was only the default route on the interface, so a router reached through other routes was shown as free); addresses in the ARP table are shown as *Seen in ARP*
- Fixed: on Windows PowerShell 5.1, names and comments with accents or symbols (e.g. →) came out garbled: API responses are now decoded as UTF-8
- New optional endpoint: `cmdb/system/sdwan`

## 0.6.0 - 2026-11-27
- FIND_NETWORK: **Hosts needed** with a growth margin (0 / 25 / 50 / 100%) sets the size of the network (e.g. 50 hosts + 25% -> /25, 126 usable); Enter runs the search. Sizes from /8 to /30
- **Subnet planner** (like a visual subnet calculator): open a network (typed, found or from *Plan*), *Divide* it in halves and *Join* it back; each subnet shows netmask, usable range, hosts and its state on the firewalls (free green, partly used amber, used red, with the networks that use it; discouraged ranges marked). Selecting a subnet fills the *Reserve* box

## 0.5.0 - 2026-11-27
- **VPN status** in the VPN tab (monitor/vpn/ipsec): up / partially up / down, phase2 up, traffic in/out MB; dialup VPNs show the connected clients. Down rows red, partial amber. OVERVIEW counts VPNs up / partially up / down
- **VPN parameters** in the VPN tab: IKE version, phase1 (proposal, DH, key life, mode, DPD, local/peer ID) and phase2 (proposal, PFS, DH, key life). Never the PSK
- **SUBNET_USAGE** tab: each internal interface network with usable addresses, hosts seen, % used, DHCP range and size, active leases, reservations
- **HOSTS** tab: ARP table, DHCP leases and DHCP reservations merged per IP, with MAC, hostname, interface, network, lease expiry
- **CLEANUP** tab: disabled policies, policies never hit or not used for `UnusedDays` (monitor/firewall/policy), address objects / groups / VIPs not referenced, static routes towards tunnels that are down
- **HEALTH** tab: FortiOS version with a PSIRT reminder, HA members, licenses and their expiry (`ExpiryWarnDays`)
- **CHANGES** tab: each load saves a snapshot of the derived inventory in `OutputFolder\history` (`HistoryKeep`) and lists what was added / removed / changed since the previous one
- Rows coloured by state (red / amber / green) in VPN, SUBNET_USAGE, HEALTH, CHANGES
- New optional endpoints: errors are warnings in the log and do not mark the firewall in error
- New settings: `UnusedDays`, `ExpiryWarnDays`, `HistoryKeep`

## 0.4.0 - 2026-11-27
- **PUBLIC_IP** tab: every address of the WAN networks (interface with a public IP and role `wan`, or with a static default route on it) with its use: network, broadcast, interface IP, gateway, VIP (NAT and policies that use it), IP pool, free. Public VIP / IP pool addresses outside the WANs are listed as *routed*. OVERVIEW: public addresses, used, free, VIPs used by no policy
- VIPs and IP pools inside an internal interface network of the same firewall are no longer listed
- VIPs: NAT detail and the accept policies that use them (also through VIP groups); `extip 0.0.0.0` is shown as the IP of the external interface
- New endpoint: `cmdb/firewall/vipgrp`
- WAN interfaces marked `WAN` in NETWORKS

## 0.3.1 - 2026-11-27
- Policies whose `dstintf` is a zone (e.g. one zone with all the IPsec tunnels) no longer apply to every tunnel of the zone: a destination counts for a tunnel only when it overlaps that tunnel's routes (or its selectors when it has no routes). Policies with the tunnel itself as `dstintf` are unchanged
- ADDRESS_MAP: the list of a block shows only the networks that occupy it (no VPN selectors, routes on the tunnel or policy destinations)
- **Update check**: *Help > Check for updates* asks GitHub for the latest release (new / latest / error). At startup the same check runs in the background and shows a message only if a newer version exists. New setting `CheckUpdatesAtStartup` (default `true`); not used by `-Auto`

## 0.3.0 - 2026-11-27
- New GUI in the HybridScope style: menu, dark header, one box per firewall with *Test*, LED and FortiOS version, step chips (Test each firewall > Load data), RVTools-style data tabs, search in the current tab, collapsible log, status bar with progress
- Data collection, rebuild and export run in a background runspace: the window no longer freezes; *Stop* cancels the running operation
- Tabs: OVERVIEW, NETWORKS, VPN, CONFLICTS, FREE_SPACE, RESERVED (data) plus ADDRESS_MAP and FIND_NETWORK
- Search by IP / CIDR: on NETWORKS, CONFLICTS, FREE_SPACE, RESERVED the rows whose network contains it; on VPN the VPNs that reach it
- Double-click on a row: window with all its fields (lists one per line) and *Copy*
- English and Italian interface (*Language* in the header)
- `-Auto`: report without GUI in `OutputFolder` (`fortiNetScope_<timestamp>.xlsx`, `fortiNetScope_LATEST.xlsx`, log, retention)
- config.json and reserved.json next to the script (settings from 0.1 / 0.2 in `%APPDATA%\FortiNetScope` are migrated at the first start); new settings `OutputFolder`, `ReservedFile`, `RetentionDays`
- Errors show the exception type, the script line and the stack

## 0.2.0 - 2026-11-27
- Effective networks of each VPN = phase2 selectors ∩ routes on the tunnel ∩ destinations of the accept policies towards the tunnel (also through zones). Selectors, routes on the tunnel and policy destinations are kept as Declared and no longer occupy address space (a VPN with 10.0.0.0/8 selectors no longer fills the whole 10/8)
- Local selectors are Declared too
- New endpoints: `cmdb/firewall/policy`, `cmdb/system/zone`
- Fixed: "Argument types do not match" on PowerShell 5.1 (array subexpression on a generic list)

## 0.1.0 - 2026-11-27
- First version: inventory of interfaces, phase1/phase2, static and dynamic routes, VIPs, IP pools; conflicts between firewalls; free space tree; find a free network; reservations; Excel / CSV export
