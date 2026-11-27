# Changelog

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
