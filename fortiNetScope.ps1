<#
.SYNOPSIS
    fortiNetScope - read-only inventory of the networks configured on FortiGate firewalls
    and of the free IPv4 address space.

.DESCRIPTION
    fortiNetScope reads, through the FortiOS REST API with a read-only token (GET only), the
    interfaces, IPsec VPNs (phase1 / phase2), static routes, dynamic routes (BGP / OSPF), firewall
    policies, zones, VIPs and IP pools of one or more FortiGates. It builds:
      - the list of every network and where it lives (firewall, interface, VPN, route...)
      - the real networks of each VPN: phase2 selectors ∩ routes on the tunnel ∩ policy destinations
      - the overlaps between different firewalls, with the destination of each side
      - the free address space in the configured pools (default RFC1918) and a "find a free network"
      - a local list of reserved networks
    It never changes anything on the firewalls.

    Ways to run it:
      GUI (default)   No parameters.
      Full report     -Auto. No window: reads config.json, collects everything and writes
                      fortiNetScope_<yyyy-MM-dd_HHmm>.xlsx (and fortiNetScope_LATEST.xlsx) in OutputFolder.
                      Use the same Windows account that saved the tokens (they are DPAPI encrypted).

.PARAMETER Auto
    Run without the GUI and write the report to OutputFolder. Exit code 0 = success, 1 = error.

.PARAMETER ConfigPath
    config.json to use. Default: config.json next to the script.

.EXAMPLE
    .\fortiNetScope.ps1
.EXAMPLE
    .\fortiNetScope.ps1 -Auto
#>
[CmdletBinding()]
param(
    [switch]$Auto,
    [string]$ConfigPath
)

$FNS_Version = '0.7.0'
$FNS_Repo = 'Thonno/fortiNetScope'
$FNS_Links = @{
    Repo     = "https://github.com/$FNS_Repo"
    Releases = "https://github.com/$FNS_Repo/releases/latest"
    Author   = 'https://github.com/Thonno'
}

$AppDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent ([Environment]::GetCommandLineArgs()[0]) }
if (-not $ConfigPath) { $ConfigPath = Join-Path $AppDir 'config.json' }

# =====================================================================================
#  CORE: strings, configuration, IP math, FortiOS API, inventory, export.
#  Used by the GUI (inside a background runspace and on the GUI thread) and by -Auto.
#  Shared state lives in $script:FNS_* variables.
#
#  PowerShell 5.1 notes (bugs already met):
#   - variable names are case-insensitive: $s and $S are the same variable
#   - no @($x) on a List[object]: copy it with foreach or .ToArray()
#   - inside .Add([pscustomobject]@{ ... }) put  'fmt' -f a, b  in parentheses
# =====================================================================================
$Core = {

    # --------------------------------------------------------------------------- strings
    $script:FNS_Str = @{
        en = @{
            'app.subtitle'     = 'FortiGate  ·  IPsec VPN  ·  IPv4 address space'
            'menu.file'        = '_File'
            'menu.settings'    = 'Firewalls and settings...'
            'menu.exit'        = 'Exit'
            'menu.help'        = '_Help'
            'menu.docs'        = 'Documentation'
            'menu.updates'     = 'Check for updates'
            'title.updates'    = 'Updates'
            'upd.checking'     = 'Checking for updates...'
            'upd.new'          = "fortiNetScope {0} is available (you have {1}).`n`nOpen the download page?"
            'upd.latest'       = 'You have the latest version ({0}).'
            'upd.ahead'        = 'This version ({0}) is newer than the latest release ({1}).'
            'upd.error'        = "Could not check for updates:`n{0}`n`nOpen the releases page on GitHub?"
            'menu.about'       = 'About fortiNetScope'
            'lbl.language'     = 'Language'
            'lbl.generated'    = 'Data as of {0}'
            'gb.config'        = 'Configuration'
            'btn.settings'     = 'Firewalls and settings'
            'btn.test'         = 'Test'
            'st.nottested'     = 'Not tested'
            'st.notoken'       = 'No token'
            'btn.load'         = 'Load data'
            'btn.stop'         = 'Stop'
            'tip.stop'         = 'Stops the running operation'
            'btn.xlsx'         = 'Export XLSX (all tabs)'
            'btn.csvall'       = 'Export CSV (all tabs)'
            'btn.tab'          = 'Export current tab'
            'btn.folder'       = 'Open reports folder'
            'lbl.search'       = 'Search in tab:'
            'tip.search'       = 'Text, or an IP / CIDR: shows the rows whose network contains it'
            'lbl.rows'         = '{0} / {1} rows'
            'flt.tip'          = 'Filter this column'
            'flt.all'          = '(Select all)'
            'flt.blank'        = '(Blanks)'
            'flt.clear'        = 'Clear filter'
            'flt.search'       = 'Search'
            'empty.ready'      = '1. Test the firewalls        2. Load data'
            'exp.log'          = 'Log'
            'st.ready'         = 'Ready'
            'st.cancelled'     = 'Cancelled'
            'st.loaded'        = 'Loaded: {0} networks, {1} VPNs, {2} conflicts'
            'st.errors'        = '{0} API errors: see the log'
            'status.by'        = 'by'
            'step.test'        = 'Test {0}'
            'job.init'         = 'Starting the engine...'
            'job.test'         = 'Testing {0}...'
            'job.load'         = 'Reading the firewalls...'
            'job.rebuild'      = 'Recalculating...'
            'job.export'       = 'Exporting...'
            'log.ready'        = 'Engine ready (fortiNetScope {0})'
            'log.connect'      = '[{0}] connecting to {1}'
            'log.status'       = '[{0}] {1} {2} build {3}, hostname {4}'
            'log.endpoint'     = '[{0}/{1}] {2}: {3} objects'
            'log.endpointErr'  = '[{0}/{1}] {2}: {3}'
            'log.statusErr'    = '[{0}] status: {1}'
            'log.inventory'    = 'Inventory: {0} networks, {1} VPNs, {2} conflicts'
            'log.excelSaved'   = 'Excel saved: {0}'
            'log.csvSaved'     = 'CSV saved in {0}'
            'log.noImportExcel' = 'ImportExcel module not found: CSV written instead of .xlsx'
            'err.generic'      = 'Error: {0}'
            'err.token'        = 'Token missing: set it in Firewalls and settings'
            'err.tokenDecrypt' = 'The token cannot be decrypted (saved by another Windows user or PC): enter it again'
            'err.401'          = '401: wrong or expired token, or this PC is not in the trusthosts of the api-user'
            'err.403'          = '403: the accprofile lacks a read permission'
            'err.404'          = '404: endpoint not available on this FortiOS version, or wrong VDOM'
            'title.error'      = 'Error'
            'title.settings'   = 'Firewalls and settings'
            'title.language'   = 'Language'
            'title.about'      = 'About'
            'title.detail'     = 'Row detail'
            'msg.restart'      = 'Restart fortiNetScope to apply the language.'
            'msg.noData'       = 'No data: press Load data first.'
            'msg.importExcel'  = "The ImportExcel module is not installed: CSV files were written in`n{0}`n`nFor .xlsx: Install-Module ImportExcel -Scope CurrentUser"
            'msg.badCidr'      = 'Invalid CIDR: {0}'
            'msg.noteRequired' = 'Enter a note (customer, purpose, ticket).'
            'msg.overlap'      = "The network {0} overlaps:`n`n{1}`n`nReserve it anyway?"
            'msg.deleteRes'    = 'Delete the reservation {0}?'
            'msg.badPools'     = 'Invalid pools: {0}'
            'msg.noFirewalls'  = 'No firewall configured: open Firewalls and settings.'
            'about.text'       = "fortiNetScope {0}`n`nRead-only inventory of the networks on FortiGate firewalls and of the free IPv4 address space.`n`n{1}`nMIT License"
            'tab.overview'     = 'OVERVIEW'
            'tab.networks'     = 'NETWORKS'
            'tab.vpn'          = 'VPN'
            'tab.conflicts'    = 'CONFLICTS'
            'tab.free'         = 'FREE_SPACE'
            'tab.reserved'     = 'RESERVED'
            'tab.public'       = 'PUBLIC_IP'
            'tab.changes'      = 'CHANGES'
            'tab.subnets'      = 'SUBNET_USAGE'
            'tab.hosts'        = 'HOSTS'
            'tab.cleanup'      = 'CLEANUP'
            'tab.health'       = 'HEALTH'
            'tab.objconf'      = 'OBJECT_CONFLICTS'
            'oc.dupAddr'       = 'Same address, different names'
            'oc.dupGrp'        = 'Same group members, different names'
            'oc.dupVip'        = 'Same VIP, different names'
            'oc.sameName'      = 'Same name, different value'
            'oc.keep'          = 'Keep (most references)'
            'oc.replace'       = 'Replace with {0} in the references, then delete'
            'oc.align'         = 'Align the definition on every firewall'
            'ov.objconf'       = 'Duplicate / conflicting objects (rows)'
            'vpn.up'           = 'up'
            'vpn.down'         = 'down'
            'vpn.partial'      = 'partially up'
            'vpn.dialup'       = 'dialup: {0} connected'
            'cl.polDisabled'   = 'Disabled policy'
            'cl.polNoHit'      = 'Policy never hit (since the counters were reset)'
            'cl.polOld'        = 'Policy not used for more than {0} days'
            'cl.lastUsed'      = 'last used {0}'
            'cl.addrUnused'    = 'Address not referenced (policies, groups, routes, phase2)'
            'cl.grpUnused'     = 'Address group not referenced'
            'cl.vipUnused'     = 'VIP not used in any policy'
            'cl.routeDown'     = 'Static route towards a tunnel that is down'
            'hl.ok'            = 'OK'
            'hl.warning'       = 'Warning'
            'hl.expired'       = 'Expired'
            'hl.license'       = 'License {0}'
            'hl.haMembers'     = '{0} members: {1}'
            'hl.psirt'         = 'Check PSIRT advisories for this version (fortiguard.com/psirt)'
            'chg.added'        = 'Added'
            'chg.removed'      = 'Removed'
            'chg.changed'      = 'Changed'
            'chg.net'          = 'Network'
            'chg.vpn'          = 'VPN'
            'chg.pub'          = 'Public IP'
            'ov.vpnUp'         = 'VPN up'
            'ov.vpnPartial'    = 'VPN partially up'
            'ov.vpnDown'       = 'VPN down'
            'ov.ipam'          = 'HOSTS, CLEANUP, HEALTH'
            'ov.hosts'         = 'Hosts seen (ARP + DHCP)'
            'ov.subnetsFull'   = 'Subnets used 90% or more'
            'ov.cleanup'       = 'Cleanup items'
            'ov.licWarn'       = 'Licenses expired or expiring'
            'ov.changes'       = 'Changes since {0}'
            'pub.network'      = 'Network'
            'pub.broadcast'    = 'Broadcast'
            'pub.gateway'      = 'Gateway'
            'pub.interface'    = 'Interface IP'
            'pub.vip'          = 'VIP'
            'pub.ippool'       = 'IP pool'
            'pub.free'         = 'Free'
            'pub.arp'          = 'Seen in ARP'
            'pub.routed'       = 'routed (not on a WAN)'
            'pub.tooLarge'     = 'larger than /22: not expanded'
            'det.noPolicy'     = 'not used in any policy'
            'ov.public'        = 'PUBLIC IP (WAN)'
            'ov.pubTotal'      = 'Public addresses on the WANs'
            'ov.pubUsed'       = 'Used (interface, gateway, VIP, IP pool)'
            'ov.pubFree'       = 'Free'
            'ov.vipNoPolicy'   = 'VIPs not used in any policy'
            'tab.map'          = 'ADDRESS_MAP'
            'tab.find'         = 'FIND_NETWORK'
            'map.hint'         = 'Green free, orange partly used, red full. Expand a block to go down to /16 and /24.'
            'map.select'       = 'Select a block'
            'map.inBlock'      = 'Networks that occupy this block'
            'map.freeBlocks'   = 'Free blocks (aggregated, max 500)'
            'map.free'         = 'free'
            'map.full'         = 'full'
            'map.partChildren' = '{0}/{1} /{2} in use'
            'map.partAddr'     = '{0}/{1} addresses in use'
            'map.disc'         = '(discouraged)'
            'map.discNote'     = 'Discouraged: {0}  {1}'
            'map.addresses'    = '{0} addresses'
            'find.size'        = 'Size  /'
            'find.within'      = 'Within'
            'find.allPools'    = 'All pools'
            'find.count'       = 'How many'
            'find.avoid'       = 'Avoid discouraged networks'
            'tip.avoid'        = 'Home-router ranges (192.168.1.0/24, FRITZ!Box...) and Docker: they clash with remote-access users'
            'btn.find'         = 'Find'
            'find.result'      = '{0}  free, in block {1}'
            'find.found'       = '{0} free /{1} networks found'
            'find.hosts'       = 'Hosts needed'
            'tip.hosts'        = 'Number of hosts; the size of the network is calculated (network and broadcast excluded)'
            'find.growth'      = 'Growth'
            'find.hostsResult' = '{0} addresses -> /{1} ({2} usable)'
            'btn.toPlan'       = 'Plan'
            'tip.toPlan'       = 'Open this network in the subnet planner'
            'plan.title'       = 'Subnet planner: divide and join (like a visual subnet calculator)'
            'plan.base'        = 'Network'
            'btn.planLoad'     = 'Open'
            'btn.planReset'    = 'Reset'
            'plan.info'        = '{0}: {1} subnets. Select a row to reserve it above.'
            'plan.subnet'      = 'Subnet'
            'plan.netmask'     = 'Netmask'
            'plan.range'       = 'Usable range'
            'plan.usable'      = 'Hosts'
            'plan.status'      = 'Status'
            'plan.used'        = 'used: {0}'
            'plan.partial'     = 'partly used: {0}'
            'btn.divide'       = 'Divide'
            'btn.join'         = 'Join'
            'plan.note'        = 'Note (double-click to edit)'
            'btn.planExport'   = 'Export'
            'tip.planExport'   = 'Plan, found networks and reservations to Excel (or CSV)'
            'btn.planReserve'  = 'Reserve subnets with a note'
            'msg.planReserve'  = "Reserve {0} subnets with their note?{1}"
            'msg.planOverlap'  = "`n`nAlready used on the firewalls:`n{0}"
            'msg.planNothing'  = 'No subnet with a note that is not reserved yet.'
            'msg.nothingToExport' = 'Nothing to export.'
            'plan.savedInfo'   = 'saved plan of {0}'
            'sheet.plan'       = 'PLAN'
            'sheet.found'      = 'FOUND'
            'find.reserveHdr'  = 'Reserve a network (select it above or type it)'
            'tip.resNote'      = 'Note: customer, purpose, ticket'
            'btn.reserve'      = 'Reserve'
            'res.title'        = 'Reserved networks'
            'btn.resDelete'    = 'Delete selected'
            'st.reserved'      = 'Reserved {0}'
            'st.resDeleted'    = 'Reservation {0} deleted'
            'set.firewalls'    = 'Firewalls'
            'set.name'         = 'Name'
            'set.host'         = 'Host / IP'
            'set.port'         = 'HTTPS admin port'
            'set.vdoms'        = 'VDOMs (comma separated)'
            'set.token'        = 'API token'
            'set.tokenSaved'   = 'Token saved (DPAPI encrypted). Leave empty to keep it.'
            'set.tokenNone'    = 'No token saved.'
            'set.skipCert'     = 'Accept an untrusted (self-signed) certificate for this host'
            'set.pools'        = 'Pools to analyse (one per line)'
            'set.disc'         = 'Discouraged networks (CIDR  # note)'
            'set.output'       = 'Reports folder'
            'set.reserved'     = 'Reserved networks file'
            'btn.new'          = 'New'
            'btn.remove'       = 'Remove'
            'btn.save'         = 'Save'
            'btn.cancel'       = 'Cancel'
            'btn.close'        = 'Close'
            'btn.copy'         = 'Copy'
            'note.zeroSel'     = 'selector 0.0.0.0/0 ignored'
            'note.routeOutside' = 'routes on the tunnel outside the selectors ({0} addresses)'
            'note.noRoute'     = 'no route on the tunnel: selectors used'
            'note.noPolicy'    = 'no accept policy towards the tunnel'
            'det.effective'    = 'effective: {0}'
            'det.towards'      = 'towards {0}'
            'det.secondary'    = 'secondary'
            'det.openDst'      = 'open destination (all / fqdn / negate)'
            'conf.resBoth'     = 'Two overlapping reservations'
            'conf.resNow'      = 'Reserved network now configured'
            'conf.shared'      = 'Segment shared between the firewalls'
            'conf.same'        = 'Same network on two firewalls'
            'conf.overlap'     = 'Overlapping networks on two firewalls'
            'ov.fw'            = 'FIREWALL'
            'ov.host'          = 'Host'
            'ov.model'         = 'Model'
            'ov.version'       = 'FortiOS'
            'ov.hostname'      = 'Hostname'
            'ov.collected'     = 'Collected'
            'ov.errors'        = 'API errors'
            'ov.net'           = 'NETWORKS'
            'ov.interfaces'    = 'Interface networks'
            'ov.routes'        = 'Routes to internal networks'
            'ov.transit'       = 'Transit routes (to another firewall)'
            'ov.vip'           = 'VIP'
            'ov.ippool'        = 'IP pools'
            'ov.vpn'           = 'IPSEC VPN'
            'ov.vpnCount'      = 'VPN (phase1)'
            'ov.vpnEff'        = 'VPN with effective networks'
            'ov.vpnNets'       = 'Effective remote networks'
            'ov.vpnNoRoute'    = 'VPN without routes on the tunnel'
            'ov.vpnNoPolicy'   = 'VPN without accept policies'
            'ov.space'         = 'ADDRESS SPACE'
            'ov.poolUsed'      = '{0} used (%)'
            'ov.poolFree24'    = '{0} free /24'
            'ov.conf'          = 'CONFLICTS'
            'ov.conflicts'     = 'Conflicts between firewalls'
            'ov.reserved'      = 'Reserved networks'
        }
        it = @{
            'app.subtitle'     = 'FortiGate  ·  VPN IPsec  ·  Spazio di indirizzamento IPv4'
            'menu.file'        = '_File'
            'menu.settings'    = 'Firewall e impostazioni...'
            'menu.exit'        = 'Esci'
            'menu.help'        = '_Aiuto'
            'menu.docs'        = 'Documentazione'
            'menu.updates'     = 'Cerca aggiornamenti'
            'title.updates'    = 'Aggiornamenti'
            'upd.checking'     = 'Ricerca aggiornamenti...'
            'upd.new'          = "È disponibile fortiNetScope {0} (tu hai la {1}).`n`nAprire la pagina di download?"
            'upd.latest'       = 'Hai già la versione più recente ({0}).'
            'upd.ahead'        = "Questa versione ({0}) è più recente dell'ultima release ({1})."
            'upd.error'        = "Impossibile cercare aggiornamenti:`n{0}`n`nAprire la pagina delle release su GitHub?"
            'menu.about'       = 'Informazioni su fortiNetScope'
            'lbl.language'     = 'Lingua'
            'lbl.generated'    = 'Dati del {0}'
            'gb.config'        = 'Configurazione'
            'btn.settings'     = 'Firewall e impostazioni'
            'btn.test'         = 'Prova'
            'st.nottested'     = 'Non provato'
            'st.notoken'       = 'Token mancante'
            'btn.load'         = 'Carica dati'
            'btn.stop'         = 'Interrompi'
            'tip.stop'         = "Interrompe l'operazione in corso"
            'btn.xlsx'         = 'Esporta XLSX (tutti i tab)'
            'btn.csvall'       = 'Esporta CSV (tutti i tab)'
            'btn.tab'          = 'Esporta tab corrente'
            'btn.folder'       = 'Apri cartella report'
            'lbl.search'       = 'Cerca nel tab:'
            'tip.search'       = 'Testo, oppure un IP / CIDR: mostra le righe la cui rete lo contiene'
            'lbl.rows'         = '{0} / {1} righe'
            'flt.tip'          = 'Filtra questa colonna'
            'flt.all'          = '(Seleziona tutto)'
            'flt.blank'        = '(Vuote)'
            'flt.clear'        = 'Togli filtro'
            'flt.search'       = 'Cerca'
            'empty.ready'      = '1. Prova i firewall        2. Carica dati'
            'exp.log'          = 'Log'
            'st.ready'         = 'Pronto'
            'st.cancelled'     = 'Annullato'
            'st.loaded'        = 'Caricate: {0} reti, {1} VPN, {2} conflitti'
            'st.errors'        = '{0} errori API: vedi il log'
            'status.by'        = 'di'
            'step.test'        = 'Prova {0}'
            'job.init'         = 'Avvio del motore...'
            'job.test'         = 'Prova {0}...'
            'job.load'         = 'Lettura dei firewall...'
            'job.rebuild'      = 'Ricalcolo...'
            'job.export'       = 'Esportazione...'
            'log.ready'        = 'Motore pronto (fortiNetScope {0})'
            'log.connect'      = '[{0}] connessione a {1}'
            'log.status'       = '[{0}] {1} {2} build {3}, hostname {4}'
            'log.endpoint'     = '[{0}/{1}] {2}: {3} oggetti'
            'log.endpointErr'  = '[{0}/{1}] {2}: {3}'
            'log.statusErr'    = '[{0}] status: {1}'
            'log.inventory'    = 'Inventario: {0} reti, {1} VPN, {2} conflitti'
            'log.excelSaved'   = 'Excel salvato: {0}'
            'log.csvSaved'     = 'CSV salvati in {0}'
            'log.noImportExcel' = 'Modulo ImportExcel non trovato: scritti CSV al posto del .xlsx'
            'err.generic'      = 'Errore: {0}'
            'err.token'        = 'Token mancante: impostalo in Firewall e impostazioni'
            'err.tokenDecrypt' = 'Token non decifrabile (salvato da un altro utente Windows o PC): reinseriscilo'
            'err.401'          = "401: token errato o scaduto, oppure il PC non è nei trusthost dell'api-user"
            'err.403'          = "403: manca un permesso di lettura nell'accprofile"
            'err.404'          = '404: endpoint non disponibile su questa versione di FortiOS, o VDOM errato'
            'title.error'      = 'Errore'
            'title.settings'   = 'Firewall e impostazioni'
            'title.language'   = 'Lingua'
            'title.about'      = 'Informazioni'
            'title.detail'     = 'Dettaglio riga'
            'msg.restart'      = 'Riavvia fortiNetScope per applicare la lingua.'
            'msg.noData'       = 'Nessun dato: premi prima Carica dati.'
            'msg.importExcel'  = "Il modulo ImportExcel non è installato: i CSV sono stati scritti in`n{0}`n`nPer l'xlsx: Install-Module ImportExcel -Scope CurrentUser"
            'msg.badCidr'      = 'CIDR non valido: {0}'
            'msg.noteRequired' = 'Inserisci una nota (cliente, scopo, ticket).'
            'msg.overlap'      = "La rete {0} si sovrappone a:`n`n{1}`n`nRiservarla comunque?"
            'msg.deleteRes'    = 'Eliminare la riserva {0}?'
            'msg.badPools'     = 'Pool non validi: {0}'
            'msg.noFirewalls'  = 'Nessun firewall configurato: apri Firewall e impostazioni.'
            'about.text'       = "fortiNetScope {0}`n`nInventario in sola lettura delle reti sui FortiGate e dello spazio IPv4 libero.`n`n{1}`nLicenza MIT"
            'tab.overview'     = 'PANORAMICA'
            'tab.networks'     = 'RETI'
            'tab.vpn'          = 'VPN'
            'tab.conflicts'    = 'CONFLITTI'
            'tab.free'         = 'SPAZIO_LIBERO'
            'tab.reserved'     = 'RISERVATE'
            'tab.public'       = 'IP_PUBBLICI'
            'tab.changes'      = 'MODIFICHE'
            'tab.subnets'      = 'USO_SUBNET'
            'tab.hosts'        = 'HOST'
            'tab.cleanup'      = 'PULIZIA'
            'tab.health'       = 'STATO'
            'tab.objconf'      = 'CONFLITTI_OGGETTI'
            'oc.dupAddr'       = 'Stesso address, nomi diversi'
            'oc.dupGrp'        = 'Gruppi con gli stessi membri, nomi diversi'
            'oc.dupVip'        = 'Stesso VIP, nomi diversi'
            'oc.sameName'      = 'Stesso nome, valore diverso'
            'oc.keep'          = 'Mantieni (più riferimenti)'
            'oc.replace'       = 'Sostituisci con {0} nei riferimenti, poi elimina'
            'oc.align'         = 'Allinea la definizione su tutti i firewall'
            'ov.objconf'       = 'Oggetti duplicati / in conflitto (righe)'
            'vpn.up'           = 'up'
            'vpn.down'         = 'down'
            'vpn.partial'      = 'parzialmente up'
            'vpn.dialup'       = 'dialup: {0} connessi'
            'cl.polDisabled'   = 'Policy disabilitata'
            'cl.polNoHit'      = "Policy mai usata (dall'ultimo azzeramento dei contatori)"
            'cl.polOld'        = 'Policy non usata da più di {0} giorni'
            'cl.lastUsed'      = 'ultimo uso {0}'
            'cl.addrUnused'    = 'Address non referenziato (policy, gruppi, route, phase2)'
            'cl.grpUnused'     = 'Gruppo di address non referenziato'
            'cl.vipUnused'     = 'VIP non usato in nessuna policy'
            'cl.routeDown'     = 'Static route verso un tunnel down'
            'hl.ok'            = 'OK'
            'hl.warning'       = 'Attenzione'
            'hl.expired'       = 'Scaduta'
            'hl.license'       = 'Licenza {0}'
            'hl.haMembers'     = '{0} membri: {1}'
            'hl.psirt'         = 'Verifica gli advisory PSIRT per questa versione (fortiguard.com/psirt)'
            'chg.added'        = 'Aggiunta'
            'chg.removed'      = 'Rimossa'
            'chg.changed'      = 'Modificata'
            'chg.net'          = 'Rete'
            'chg.vpn'          = 'VPN'
            'chg.pub'          = 'IP pubblico'
            'ov.vpnUp'         = 'VPN up'
            'ov.vpnPartial'    = 'VPN parzialmente up'
            'ov.vpnDown'       = 'VPN down'
            'ov.ipam'          = 'HOST, PULIZIA, STATO'
            'ov.hosts'         = 'Host visti (ARP + DHCP)'
            'ov.subnetsFull'   = 'Subnet usate al 90% o più'
            'ov.cleanup'       = 'Voci da ripulire'
            'ov.licWarn'       = 'Licenze scadute o in scadenza'
            'ov.changes'       = 'Modifiche dal {0}'
            'pub.network'      = 'Rete'
            'pub.broadcast'    = 'Broadcast'
            'pub.gateway'      = 'Gateway'
            'pub.interface'    = 'IP interfaccia'
            'pub.vip'          = 'VIP'
            'pub.ippool'       = 'IP pool'
            'pub.free'         = 'Libero'
            'pub.arp'          = 'Visto in ARP'
            'pub.routed'       = 'instradato (non su una WAN)'
            'pub.tooLarge'     = 'più grande di /22: non espansa'
            'det.noPolicy'     = 'non usato in nessuna policy'
            'ov.public'        = 'IP PUBBLICI (WAN)'
            'ov.pubTotal'      = 'Indirizzi pubblici sulle WAN'
            'ov.pubUsed'       = 'Usati (interfaccia, gateway, VIP, IP pool)'
            'ov.pubFree'       = 'Liberi'
            'ov.vipNoPolicy'   = 'VIP non usati in nessuna policy'
            'tab.map'          = 'MAPPA_INDIRIZZI'
            'tab.find'         = 'TROVA_RETE'
            'map.hint'         = 'Verde libera, arancio in parte usata, rosso piena. Espandi un blocco per scendere a /16 e /24.'
            'map.select'       = 'Seleziona un blocco'
            'map.inBlock'      = 'Reti che occupano questo blocco'
            'map.freeBlocks'   = 'Blocchi liberi (aggregati, max 500)'
            'map.free'         = 'libera'
            'map.full'         = 'piena'
            'map.partChildren' = '{0}/{1} /{2} in uso'
            'map.partAddr'     = '{0}/{1} indirizzi in uso'
            'map.disc'         = '(sconsigliata)'
            'map.discNote'     = 'Sconsigliata: {0}  {1}'
            'map.addresses'    = '{0} indirizzi'
            'find.size'        = 'Dimensione  /'
            'find.within'      = 'Dentro a'
            'find.allPools'    = 'Tutti i pool'
            'find.count'       = 'Quante'
            'find.avoid'       = 'Evita reti sconsigliate'
            'tip.avoid'        = 'Range dei router domestici (192.168.1.0/24, FRITZ!Box...) e Docker: vanno in conflitto con gli utenti in remote access'
            'btn.find'         = 'Cerca'
            'find.result'      = '{0}  libera, nel blocco {1}'
            'find.found'       = 'Trovate {0} reti /{1} libere'
            'find.hosts'       = 'Host necessari'
            'tip.hosts'        = 'Numero di host; la dimensione della rete viene calcolata (esclusi rete e broadcast)'
            'find.growth'      = 'Crescita'
            'find.hostsResult' = '{0} indirizzi -> /{1} ({2} utilizzabili)'
            'btn.toPlan'       = 'Pianifica'
            'tip.toPlan'       = 'Apre questa rete nel pianificatore subnet'
            'plan.title'       = 'Pianificatore subnet: dividi e unisci (come un visual subnet calculator)'
            'plan.base'        = 'Rete'
            'btn.planLoad'     = 'Apri'
            'btn.planReset'    = 'Ripristina'
            'plan.info'        = '{0}: {1} subnet. Seleziona una riga per riservarla qui sopra.'
            'plan.subnet'      = 'Subnet'
            'plan.netmask'     = 'Netmask'
            'plan.range'       = 'Range utilizzabile'
            'plan.usable'      = 'Host'
            'plan.status'      = 'Stato'
            'plan.used'        = 'usata: {0}'
            'plan.partial'     = 'in parte usata: {0}'
            'btn.divide'       = 'Dividi'
            'btn.join'         = 'Unisci'
            'plan.note'        = 'Nota (doppio clic per scrivere)'
            'btn.planExport'   = 'Esporta'
            'tip.planExport'   = 'Piano, reti trovate e riservate in Excel (o CSV)'
            'btn.planReserve'  = 'Riserva le subnet con nota'
            'msg.planReserve'  = "Riservare {0} subnet con la loro nota?{1}"
            'msg.planOverlap'  = "`n`nGià usate sui firewall:`n{0}"
            'msg.planNothing'  = 'Nessuna subnet con nota ancora da riservare.'
            'msg.nothingToExport' = 'Niente da esportare.'
            'plan.savedInfo'   = 'piano salvato il {0}'
            'sheet.plan'       = 'PIANO'
            'sheet.found'      = 'TROVATE'
            'find.reserveHdr'  = 'Riserva una rete (selezionala sopra o scrivila)'
            'tip.resNote'      = 'Nota: cliente, scopo, ticket'
            'btn.reserve'      = 'Riserva'
            'res.title'        = 'Reti riservate'
            'btn.resDelete'    = 'Elimina selezionata'
            'st.reserved'      = 'Riservata {0}'
            'st.resDeleted'    = 'Riserva {0} eliminata'
            'set.firewalls'    = 'Firewall'
            'set.name'         = 'Nome'
            'set.host'         = 'Host / IP'
            'set.port'         = 'Porta HTTPS admin'
            'set.vdoms'        = 'VDOM (separati da virgola)'
            'set.token'        = 'Token API'
            'set.tokenSaved'   = 'Token salvato (cifrato DPAPI). Lascia vuoto per non cambiarlo.'
            'set.tokenNone'    = 'Nessun token salvato.'
            'set.skipCert'     = 'Accetta un certificato non attendibile (self-signed) per questo host'
            'set.pools'        = 'Pool da analizzare (uno per riga)'
            'set.disc'         = 'Reti sconsigliate (CIDR  # nota)'
            'set.output'       = 'Cartella report'
            'set.reserved'     = 'File reti riservate'
            'btn.new'          = 'Nuovo'
            'btn.remove'       = 'Rimuovi'
            'btn.save'         = 'Salva'
            'btn.cancel'       = 'Annulla'
            'btn.close'        = 'Chiudi'
            'btn.copy'         = 'Copia'
            'note.zeroSel'     = 'selector 0.0.0.0/0 ignorato'
            'note.routeOutside' = 'route sul tunnel fuori dai selector ({0} indirizzi)'
            'note.noRoute'     = 'nessuna route sul tunnel: uso i selector'
            'note.noPolicy'    = 'nessuna policy accept verso il tunnel'
            'det.effective'    = 'effettiva: {0}'
            'det.towards'      = 'verso {0}'
            'det.secondary'    = 'secondario'
            'det.openDst'      = 'destinazione aperta (all / fqdn / negate)'
            'conf.resBoth'     = 'Due reti riservate sovrapposte'
            'conf.resNow'      = 'Rete riservata ora presente in configurazione'
            'conf.shared'      = 'Segmento condiviso tra i firewall'
            'conf.same'        = 'Stessa rete su due firewall'
            'conf.overlap'     = 'Reti sovrapposte su due firewall'
            'ov.fw'            = 'FIREWALL'
            'ov.host'          = 'Host'
            'ov.model'         = 'Modello'
            'ov.version'       = 'FortiOS'
            'ov.hostname'      = 'Hostname'
            'ov.collected'     = 'Raccolta'
            'ov.errors'        = 'Errori API'
            'ov.net'           = 'RETI'
            'ov.interfaces'    = 'Reti su interfacce'
            'ov.routes'        = 'Route verso reti interne'
            'ov.transit'       = "Route di transito (verso un altro firewall)"
            'ov.vip'           = 'VIP'
            'ov.ippool'        = 'IP pool'
            'ov.vpn'           = 'VPN IPSEC'
            'ov.vpnCount'      = 'VPN (phase1)'
            'ov.vpnEff'        = 'VPN con reti effettive'
            'ov.vpnNets'       = 'Reti remote effettive'
            'ov.vpnNoRoute'    = 'VPN senza route sul tunnel'
            'ov.vpnNoPolicy'   = 'VPN senza policy accept'
            'ov.space'         = 'SPAZIO DI INDIRIZZAMENTO'
            'ov.poolUsed'      = '{0} usato (%)'
            'ov.poolFree24'    = '{0} /24 libere'
            'ov.conf'          = 'CONFLITTI'
            'ov.conflicts'     = 'Conflitti tra firewall'
            'ov.reserved'      = 'Reti riservate'
        }
    }

    # column headers (data properties are English; Italian headers for display / export)
    $script:FNS_Cols = @{
        it = @{
            Network = 'Rete'; Category = 'Categoria'; Role = 'Ruolo'; Object = 'Oggetto'; Detail = 'Dettaglio'; Source = 'Fonte'
            Interface = 'Interfaccia'; EffectiveNetworks = 'RetiEffettive'; Method = 'Metodo'; Selectors = 'Selector'; Routes = 'Route'
            Policies = 'Policy'; LocalSelectors = 'SelectorLocali'; Notes = 'Note'; Comment = 'Commento'; Severity = 'Gravità'
            NetworkA = 'ReteA'; TargetA = 'DestinazioneA'; NetworkB = 'ReteB'; TargetB = 'DestinazioneB'; Note = 'Nota'
            FreeNetwork = 'ReteLibera'; Prefix = 'Prefisso'; Addresses = 'Indirizzi'; Created = 'Creata'; By = 'Da'
            Issue = 'Problema'; References = 'Riferimenti'; RefCount = 'NumRiferimenti'; Suggestion = 'Suggerimento'
            Usage = 'Uso'; Objects = 'Oggetti'; UsableRange = 'RangeUtilizzabile'; Hosts = 'Host'
            Status = 'Stato'; TrafficMB = 'TrafficoMB_in_out'; Phase2Params = 'ParametriPhase2'; Usable = 'Utilizzabili'; Seen = 'Visti'; UsedPct = 'Uso%'
            DhcpRange = 'RangeDHCP'; DhcpSize = 'DimensioneDHCP'; Leases = 'LeaseAttivi'; ReservedIPs = 'Riservati'; Type = 'Tipo'; Item = 'Voce'
            Value = 'Valore'; Expires = 'Scadenza'; DaysLeft = 'GiorniRimasti'; Change = 'Modifica'; Before = 'Prima'; After = 'Dopo'
            Metric = 'Metrica'; TOTAL = 'TOTALE'
        }
    }

    function T {
        <#
        .SYNOPSIS
            Localized string for Key (current language, falling back to English), formatted with Args2.
        #>
        param([string]$Key, [object[]]$Args2)
        $lang = if ($script:FNS_Lang) { $script:FNS_Lang } else { 'en' }
        $text = $script:FNS_Str[$lang][$Key]
        if (-not $text) { $text = $script:FNS_Str['en'][$Key] }
        if (-not $text) { $text = $Key }
        if ($null -ne $Args2 -and $Args2.Count) { $text -f $Args2 } else { $text }
    }

    function Get-FNSHeader {
        param([string]$Name)
        $lang = if ($script:FNS_Lang) { $script:FNS_Lang } else { 'en' }
        if ($script:FNS_Cols.ContainsKey($lang) -and $script:FNS_Cols[$lang].ContainsKey($Name)) { $script:FNS_Cols[$lang][$Name] } else { $Name }
    }

    # --------------------------------------------------------------------------- logging
    function Write-FNSLog {
        <#
        .SYNOPSIS
            Timestamped log line to the GUI log queue (or the console) and to the log file.
        #>
        param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
        $line = '{0:HH:mm:ss} [{1}] {2}' -f (Get-Date), $Level, $Message
        if ($script:FNS_Sync) { $script:FNS_Sync.Log.Enqueue($line) } else { [Console]::WriteLine($line) }
        if ($script:FNS_LogFile) { Add-Content -Path $script:FNS_LogFile -Value $line -Encoding UTF8 }
    }

    function Format-FNSError {
        # exception type + message + script line + stack: shown in the GUI and in the log
        param($Err)
        $pos = ''
        if ($Err.InvocationInfo -and $Err.InvocationInfo.Line) { $pos = "line $($Err.InvocationInfo.ScriptLineNumber): $($Err.InvocationInfo.Line.Trim())" }
        "$($Err.Exception.GetType().FullName): $($Err.Exception.Message)`r`n$pos`r`n$($Err.ScriptStackTrace)"
    }

    # --------------------------------------------------------------------------- updates
    function Get-FNSLatestRelease {
        <#
        .SYNOPSIS
            Latest fortiNetScope release on GitHub (public API, no sign-in). Used by Help > Check for updates.
        #>
        param([string]$Repo)
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        # corporate proxies that need the Windows sign-in
        try { [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } catch { }
        $release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ 'User-Agent' = 'fortiNetScope'; Accept = 'application/vnd.github+json' } -TimeoutSec 15 -UseBasicParsing
        [pscustomobject]@{ Version = ("$($release.tag_name)" -replace '^[vV]', ''); Url = "$($release.html_url)" }
    }

    function Compare-FNSVersion {
        # -1 / 0 / 1 like [version].CompareTo; string comparison for odd tags
        param([string]$Left, [string]$Right)
        $l = $null; $r = $null
        if ([version]::TryParse($Left, [ref]$l) -and [version]::TryParse($Right, [ref]$r)) { return $l.CompareTo($r) }
        [string]::Compare($Left, $Right, [StringComparison]::OrdinalIgnoreCase)
    }

    # --------------------------------------------------------------------------- configuration
    function Get-FNSDefaultConfig {
        [ordered]@{
            Language      = ''
            Firewalls     = @()
            Pools         = @('10.0.0.0/8', '172.16.0.0/12', '192.168.0.0/16')
            Discouraged   = @(
                '192.168.0.0/24   # home routers',
                '192.168.1.0/24   # ISP routers (TIM, Vodafone, WindTre, Fastweb, Iliad)',
                '192.168.2.0/24   # home routers',
                '192.168.8.0/24   # 4G/5G routers',
                '192.168.10.0/24  # home routers',
                '192.168.100.0/24 # modem / ONT',
                '192.168.178.0/24 # FRITZ!Box',
                '10.0.0.0/24      # home routers',
                '10.0.1.0/24      # home routers',
                '172.17.0.0/16    # Docker default bridge',
                '172.18.0.0/16    # Docker user-defined networks'
            )
            OutputFolder  = ''
            ReservedFile  = 'reserved.json'
            RetentionDays = 90
            CheckUpdatesAtStartup = $true
            UnusedDays    = 90
            ExpiryWarnDays = 60
            HistoryKeep   = 50
        }
    }

    function ConvertTo-FNSFirewall {
        param($Item)
        [pscustomobject]@{
            Name          = "$($Item.Name)"
            Host          = "$($Item.Host)"
            Port          = $(if ($Item.Port) { [int]$Item.Port } else { 443 })
            Vdoms         = @($(if ($Item.Vdoms) { $Item.Vdoms } else { 'root' }) | ForEach-Object { "$_" } | Where-Object { $_ })
            TokenEnc      = "$($Item.TokenEnc)"
            SkipCertCheck = [bool]$Item.SkipCertCheck
        }
    }

    function Read-FNSConfig {
        param([string]$Path)
        if (-not (Test-Path $Path)) {
            $def = Get-FNSDefaultConfig
            # migration from 0.1/0.2 (config in %APPDATA%\FortiNetScope): firewalls and tokens of the same Windows user
            $old = if ($env:APPDATA) { Join-Path $env:APPDATA 'FortiNetScope\config.json' } else { '' }
            if ($old -and (Test-Path $old)) {
                try {
                    $oc = Get-Content $old -Raw -Encoding UTF8 | ConvertFrom-Json
                    if ($oc.Firewalls) { $def.Firewalls = @($oc.Firewalls | ForEach-Object { ConvertTo-FNSFirewall $_ }) }
                    if ($oc.Pools) { $def.Pools = @($oc.Pools) }
                    if ($oc.Discouraged) { $def.Discouraged = @($oc.Discouraged) }
                } catch { }
            }
            $def | ConvertTo-Json -Depth 6 | Set-Content -Path $Path -Encoding UTF8
        }
        $cfg = Get-Content -Path $Path -Raw -Encoding UTF8 | ConvertFrom-Json
        $defaults = Get-FNSDefaultConfig
        foreach ($key in $defaults.Keys) {
            if (-not ($cfg.PSObject.Properties.Name -contains $key)) { $cfg | Add-Member -NotePropertyName $key -NotePropertyValue $defaults[$key] }
        }
        if (-not $cfg.Language) { $cfg.Language = if ((Get-Culture).TwoLetterISOLanguageName -eq 'it') { 'it' } else { 'en' } }
        $cfg.Firewalls = @($cfg.Firewalls | Where-Object { $_ } | ForEach-Object { ConvertTo-FNSFirewall $_ })
        $cfg.Pools = @($cfg.Pools | Where-Object { $_ } | ForEach-Object { "$_" })
        $cfg.Discouraged = @($cfg.Discouraged | Where-Object { $_ } | ForEach-Object { "$_" })
        $cfg
    }

    function Save-FNSConfig {
        param($Cfg, [string]$Path)
        $Cfg | ConvertTo-Json -Depth 6 | Set-Content -Path $Path -Encoding UTF8
    }

    function Get-FNSOutputFolder {
        param($Cfg)
        $folder = if ($Cfg.OutputFolder) { $Cfg.OutputFolder } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'fortiNetScope' }
        if (-not (Test-Path $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        $folder
    }

    function Get-FNSReservedPath {
        param($Cfg)
        $file = if ($Cfg.ReservedFile) { "$($Cfg.ReservedFile)" } else { 'reserved.json' }
        if ([IO.Path]::IsPathRooted($file)) { $file } else { Join-Path $script:FNS_AppDir $file }
    }

    function Protect-FNSToken {
        param([string]$Plain)
        ConvertTo-SecureString $Plain -AsPlainText -Force | ConvertFrom-SecureString
    }

    function Unprotect-FNSToken {
        param([string]$Enc)
        if ([string]::IsNullOrWhiteSpace($Enc)) { return '' }
        $ss = ConvertTo-SecureString $Enc
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
        try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }

    function Read-FNSReservations {
        param($Cfg)
        $path = Get-FNSReservedPath $Cfg
        if (-not (Test-Path $path)) {
            # migration from 0.1/0.2
            $old = if ($env:APPDATA) { Join-Path $env:APPDATA 'FortiNetScope\reserved.json' } else { '' }
            if ($old -and (Test-Path $old)) { Copy-Item $old $path -Force } else { return @() }
        }
        $data = Get-Content $path -Raw -Encoding UTF8 | ConvertFrom-Json
        @($data | Where-Object { $_ -and $_.Cidr })
    }

    function Save-FNSReservations {
        param($Cfg, $List)
        $path = Get-FNSReservedPath $Cfg
        $arr = New-Object System.Collections.Generic.List[object]
        if ($null -ne $List) { foreach ($item in $List) { if ($null -ne $item) { $arr.Add($item) } } }
        if ($arr.Count -eq 0) { '[]' | Set-Content -Path $path -Encoding UTF8; return }
        ConvertTo-Json -InputObject $arr.ToArray() -Depth 4 | Set-Content -Path $path -Encoding UTF8
    }

    # --------------------------------------------------------------------------- IPv4 math
    function ConvertTo-IpInt([string]$Ip) {
        $parts = $Ip.Trim().Split('.')
        if ($parts.Count -ne 4) { throw "Invalid IP: $Ip" }
        [int64]$n = 0
        foreach ($octet in $parts) {
            $v = [int64]0
            if (-not [int64]::TryParse($octet, [ref]$v) -or $v -lt 0 -or $v -gt 255) { throw "Invalid IP: $Ip" }
            $n = ($n -shl 8) + $v
        }
        return $n
    }

    function ConvertFrom-IpInt([int64]$n) {
        '{0}.{1}.{2}.{3}' -f (($n -shr 24) -band 255), (($n -shr 16) -band 255), (($n -shr 8) -band 255), ($n -band 255)
    }

    function Get-BlockSize([int]$Prefix) { [int64]1 -shl (32 - $Prefix) }

    function Test-FNSPublicIp([int64]$Ip) {
        # false for private, CGNAT, loopback, link-local, benchmark and multicast/reserved ranges
        if (-not $script:FNS_NonPublic) {
            $script:FNS_NonPublic = @(foreach ($c in '0.0.0.0/8', '10.0.0.0/8', '100.64.0.0/10', '127.0.0.0/8', '169.254.0.0/16', '172.16.0.0/12', '192.168.0.0/16', '198.18.0.0/15', '224.0.0.0/3') {
                    $n = ConvertTo-Net $c; , @($n.Start, $n.End)
                })
        }
        foreach ($range in $script:FNS_NonPublic) { if ($Ip -ge $range[0] -and $Ip -le $range[1]) { return $false } }
        $true
    }

    function Get-PrefixFromMask([string]$Mask) {
        $n = ConvertTo-IpInt $Mask
        $c = 0
        for ($i = 31; $i -ge 0; $i--) { if ($n -band ([int64]1 -shl $i)) { $c++ } else { break } }
        if (($n -band ((Get-BlockSize $c) - 1)) -ne 0) { throw "Non-contiguous mask: $Mask" }
        return $c
    }

    function New-Net([int64]$Start, [int]$Prefix) {
        $size = Get-BlockSize $Prefix
        [pscustomobject]@{
            Start  = $Start
            End    = $Start + $size - 1
            Prefix = $Prefix
            Cidr   = ('{0}/{1}' -f (ConvertFrom-IpInt $Start), $Prefix)
        }
    }

    # "a.b.c.d/nn", "a.b.c.d m.m.m.m", "a.b.c.d/m.m.m.m", "a.b.c.d" -> normalized network, or $null
    function ConvertTo-Net([string]$Text) {
        if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
        $t = $Text.Trim().Trim('"')
        try {
            if ($t -match '^(\d{1,3}(?:\.\d{1,3}){3})\s*/\s*(\d{1,2})$') { $ip = $Matches[1]; $pfx = [int]$Matches[2] }
            elseif ($t -match '^(\d{1,3}(?:\.\d{1,3}){3})(?:\s+|\s*/\s*)(\d{1,3}(?:\.\d{1,3}){3})$') { $ip = $Matches[1]; $pfx = Get-PrefixFromMask $Matches[2] }
            elseif ($t -match '^(\d{1,3}(?:\.\d{1,3}){3})$') { $ip = $Matches[1]; $pfx = 32 }
            else { return $null }
            if ($pfx -lt 0 -or $pfx -gt 32) { return $null }
            $n = ConvertTo-IpInt $ip
            $size = Get-BlockSize $pfx
            return New-Net ($n - ($n % $size)) $pfx
        } catch { return $null }
    }

    # range start-end -> minimal list of CIDRs
    function ConvertFrom-Range([int64]$RangeStart, [int64]$RangeEnd) {
        $out = New-Object System.Collections.Generic.List[object]
        [int64]$cur = $RangeStart
        while ($cur -le $RangeEnd) {
            $p = 32
            while ($p -gt 0) {
                $size = Get-BlockSize ($p - 1)
                if (($cur % $size) -ne 0) { break }
                if (($cur + $size - 1) -gt $RangeEnd) { break }
                $p--
            }
            $out.Add((New-Net $cur $p))
            $cur += Get-BlockSize $p
        }
        return , $out
    }

    # "a.b.c.d" or "a.b.c.d-e.f.g.h"
    function ConvertFrom-RangeText([string]$Text) {
        $out = New-Object System.Collections.Generic.List[object]
        if ([string]::IsNullOrWhiteSpace($Text)) { return , $out }
        try {
            if ($Text.Contains('-')) {
                $ends = $Text.Split('-', 2)
                foreach ($n in (ConvertFrom-Range (ConvertTo-IpInt $ends[0]) (ConvertTo-IpInt $ends[1]))) { $out.Add($n) }
            } else {
                $n = ConvertTo-Net $Text
                if ($n) { $out.Add($n) }
            }
        } catch { }
        return , $out
    }

    function Merge-Intervals($Items) {
        # explicit copy with [int64]: no @() on List[object]
        $tmp = New-Object System.Collections.Generic.List[object]
        if ($null -ne $Items) {
            foreach ($it in $Items) { if ($null -ne $it) { $tmp.Add([pscustomobject]@{ Start = [int64]$it.Start; End = [int64]$it.End }) } }
        }
        $res = New-Object System.Collections.Generic.List[object]
        if ($tmp.Count -eq 0) { return , $res }
        foreach ($iv in ($tmp | Sort-Object Start, End)) {
            if ($res.Count -gt 0 -and $iv.Start -le ($res[$res.Count - 1].End + 1)) {
                if ($iv.End -gt $res[$res.Count - 1].End) { $res[$res.Count - 1].End = $iv.End }
            } else { $res.Add($iv) }
        }
        return , $res
    }

    function Get-NetUnion($Nets) {
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($iv in (Merge-Intervals $Nets)) { foreach ($n in (ConvertFrom-Range $iv.Start $iv.End)) { $out.Add($n) } }
        return , $out
    }

    function Get-NetIntersection($NetsA, $NetsB) {
        $out = New-Object System.Collections.Generic.List[object]
        $ma = Merge-Intervals $NetsA
        $mb = Merge-Intervals $NetsB
        $i = 0; $j = 0
        while ($i -lt $ma.Count -and $j -lt $mb.Count) {
            [int64]$lo = [math]::Max($ma[$i].Start, $mb[$j].Start)
            [int64]$hi = [math]::Min($ma[$i].End, $mb[$j].End)
            if ($lo -le $hi) { foreach ($n in (ConvertFrom-Range $lo $hi)) { $out.Add($n) } }
            if ($ma[$i].End -lt $mb[$j].End) { $i++ } else { $j++ }
        }
        return , $out
    }

    function Get-NetTotal($Nets) {
        [int64]$total = 0
        foreach ($iv in (Merge-Intervals $Nets)) { $total += ($iv.End - $iv.Start + 1) }
        return $total
    }

    # --- used space ($script:FNS_Inv.UsedStarts / UsedEnds: sorted, disjoint)
    function Find-FirstUsedIndex([int64]$Value) {
        $ends = $script:FNS_Inv.UsedEnds
        $lo = 0; $hi = $ends.Length
        while ($lo -lt $hi) {
            $mid = [int][math]::Floor(($lo + $hi) / 2)
            if ($ends[$mid] -lt $Value) { $lo = $mid + 1 } else { $hi = $mid }
        }
        return $lo
    }

    # used addresses in [RangeStart, RangeEnd] and number of sub-blocks of ChildSize touched
    function Measure-Usage([int64]$RangeStart, [int64]$RangeEnd, [int64]$ChildSize) {
        $starts = $script:FNS_Inv.UsedStarts; $ends = $script:FNS_Inv.UsedEnds
        [int64]$used = 0; [int64]$touched = 0; [int64]$last = -1
        for ($i = (Find-FirstUsedIndex $RangeStart); $i -lt $starts.Length; $i++) {
            if ($starts[$i] -gt $RangeEnd) { break }
            [int64]$ovS = [math]::Max($starts[$i], $RangeStart)
            [int64]$ovE = [math]::Min($ends[$i], $RangeEnd)
            $used += ($ovE - $ovS + 1)
            [int64]$first = [math]::Floor([double]($ovS - $RangeStart) / $ChildSize)
            [int64]$lastIdx = [math]::Floor([double]($ovE - $RangeStart) / $ChildSize)
            if ($first -le $last) { $first = $last + 1 }
            if ($lastIdx -ge $first) { $touched += ($lastIdx - $first + 1) }
            if ($lastIdx -gt $last) { $last = $lastIdx }
        }
        [pscustomobject]@{ Used = $used; Touched = $touched }
    }

    function Get-FreeGaps([int64]$RangeStart, [int64]$RangeEnd) {
        $starts = $script:FNS_Inv.UsedStarts; $ends = $script:FNS_Inv.UsedEnds
        $out = New-Object System.Collections.Generic.List[object]
        [int64]$cur = $RangeStart
        for ($i = (Find-FirstUsedIndex $RangeStart); $i -lt $starts.Length; $i++) {
            if ($starts[$i] -gt $RangeEnd) { break }
            if ($starts[$i] -gt $cur) { $out.Add([pscustomobject]@{ Start = $cur; End = [int64][math]::Min($starts[$i] - 1, $RangeEnd) }) }
            if ($ends[$i] + 1 -gt $cur) { $cur = $ends[$i] + 1 }
            if ($cur -gt $RangeEnd) { break }
        }
        if ($cur -le $RangeEnd) { $out.Add([pscustomobject]@{ Start = $cur; End = $RangeEnd }) }
        return , $out
    }

    function Get-FreeCidrs([int64]$RangeStart, [int64]$RangeEnd) {
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($g in (Get-FreeGaps $RangeStart $RangeEnd)) { foreach ($n in (ConvertFrom-Range $g.Start $g.End)) { $out.Add($n) } }
        return , $out
    }

    function Get-DiscouragedNets {
        param($Cfg)
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($line in $Cfg.Discouraged) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            $parts = "$line".Split('#', 2)
            $n = ConvertTo-Net $parts[0]
            if ($n) {
                $note = if ($parts.Count -gt 1) { $parts[1].Trim() } else { '' }
                $out.Add([pscustomobject]@{ Start = $n.Start; End = $n.End; Cidr = $n.Cidr; Note = $note })
            }
        }
        return , $out
    }

    function Get-PoolNets {
        param($Cfg)
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($p in $Cfg.Pools) { $n = ConvertTo-Net $p; if ($n) { $out.Add($n) } }
        return , $out
    }

    function Find-FNSFreeNetworks {
        param([int]$Prefix, $Within, [bool]$AvoidDiscouraged, [int]$Count)
        $out = New-Object System.Collections.Generic.List[object]
        $size = Get-BlockSize $Prefix
        foreach ($w in $Within) {
            if ($w.Prefix -gt $Prefix) { continue }
            foreach ($g in (Get-FreeGaps $w.Start $w.End)) {
                [int64]$cand = [int64][math]::Ceiling([double]$g.Start / $size) * $size
                while (($cand + $size - 1) -le $g.End) {
                    [int64]$candEnd = $cand + $size - 1
                    if ($AvoidDiscouraged) {
                        $hit = $null
                        foreach ($d in $script:FNS_Inv.Discouraged) { if ($d.Start -le $candEnd -and $cand -le $d.End) { $hit = $d; break } }
                        if ($hit) { $cand = [int64][math]::Ceiling([double]($hit.End + 1) / $size) * $size; continue }
                    }
                    $n = New-Net $cand $Prefix
                    $gapText = ('{0} - {1}' -f (ConvertFrom-IpInt $g.Start), (ConvertFrom-IpInt $g.End))
                    $label = (T 'find.result' @($n.Cidr.PadRight(19), $gapText))
                    $out.Add([pscustomobject]@{ Cidr = $n.Cidr; Label = $label })
                    if ($out.Count -ge $Count) { return , $out }
                    $cand += $size
                }
            }
        }
        return , $out
    }

    # --------------------------------------------------------------------------- FortiOS REST API
    $script:FNS_Endpoints = [ordered]@{
        interface = '/api/v2/cmdb/system/interface'
        zone      = '/api/v2/cmdb/system/zone'
        phase1    = '/api/v2/cmdb/vpn.ipsec/phase1-interface'
        phase2    = '/api/v2/cmdb/vpn.ipsec/phase2-interface'
        address   = '/api/v2/cmdb/firewall/address'
        addrgrp   = '/api/v2/cmdb/firewall/addrgrp'
        static    = '/api/v2/cmdb/router/static'
        policy    = '/api/v2/cmdb/firewall/policy'
        vip       = '/api/v2/cmdb/firewall/vip'
        vipgrp    = '/api/v2/cmdb/firewall/vipgrp'
        ippool    = '/api/v2/cmdb/firewall/ippool'
        routes    = '/api/v2/monitor/router/ipv4'
        dhcpserver = '/api/v2/cmdb/system.dhcp/server'
        dhcpleases = '/api/v2/monitor/system/dhcp'
        arp       = '/api/v2/monitor/network/arp'
        ipsec     = '/api/v2/monitor/vpn/ipsec'
        policystats = '/api/v2/monitor/firewall/policy'
        license   = '/api/v2/monitor/license/status'
        hapeer    = '/api/v2/monitor/system/ha-peer'
        sdwan     = '/api/v2/cmdb/system/sdwan'
    }
    # optional endpoints: an error is a warning in the log, not an error of the firewall
    $script:FNS_Optional = @('dhcpserver', 'dhcpleases', 'arp', 'ipsec', 'policystats', 'license', 'hapeer', 'sdwan')

    function Initialize-FNSTls {
        param($Cfg)
        if ($PSVersionTable.PSVersion.Major -ge 6) { return }
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
        if (-not ('FnsCertPolicy' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
public static class FnsCertPolicy {
    public static readonly HashSet<string> SkipHosts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    public static bool Validate(object sender, X509Certificate cert, X509Chain chain, SslPolicyErrors errors) {
        if (errors == SslPolicyErrors.None) return true;
        HttpWebRequest req = sender as HttpWebRequest;
        return req != null && SkipHosts.Contains(req.RequestUri.Host);
    }
    public static void Enable() {
        ServicePointManager.ServerCertificateValidationCallback = new RemoteCertificateValidationCallback(Validate);
    }
}
'@
        }
        [FnsCertPolicy]::SkipHosts.Clear()
        foreach ($fw in $Cfg.Firewalls) { if ($fw.SkipCertCheck) { [void][FnsCertPolicy]::SkipHosts.Add($fw.Host) } }
        [FnsCertPolicy]::Enable()
    }

    function Get-FNSApiError {
        param($Err)
        $msg = $Err.Exception.Message
        $code = $null
        try { $code = [int]$Err.Exception.Response.StatusCode } catch { }
        switch ($code) {
            401 { return "$msg ($(T 'err.401'))" }
            403 { return "$msg ($(T 'err.403'))" }
            404 { return "$msg ($(T 'err.404'))" }
            default { return $msg }
        }
    }

    function Invoke-FNSApi {
        param($Fw, [string]$Path, [string]$Vdom, [string]$Token)
        $sep = if ($Path.Contains('?')) { '&' } else { '?' }
        $uri = 'https://{0}:{1}{2}{3}vdom={4}' -f $Fw.Host, $Fw.Port, $Path, $sep, [uri]::EscapeDataString($Vdom)
        $params = @{
            Uri         = $uri
            Method      = 'Get'
            Headers     = @{ Authorization = "Bearer $Token"; Accept = 'application/json' }
            TimeoutSec  = 60
            ErrorAction = 'Stop'
        }
        if ($PSVersionTable.PSVersion.Major -ge 6) {
            if ($Fw.SkipCertCheck) { $params.SkipCertificateCheck = $true }
            return Invoke-RestMethod @params
        }
        # PowerShell 5.1: Invoke-RestMethod decodes a response without charset as ISO-8859-1 (names / comments with
        # accents or symbols such as -> came out garbled): read the bytes and decode them as UTF-8
        $params.UseBasicParsing = $true
        $resp = Invoke-WebRequest @params
        $text = [System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
        $text | ConvertFrom-Json
    }

    function Get-FNSResults {
        param($Response)
        $out = New-Object System.Collections.Generic.List[object]
        if ($null -ne $Response -and $null -ne $Response.results) { foreach ($r in $Response.results) { if ($null -ne $r) { $out.Add($r) } } }
        return , $out.ToArray()
    }

    function Get-FNSToken {
        param($Fw)
        if (-not $Fw.TokenEnc) { throw (T 'err.token') }
        try { $tok = Unprotect-FNSToken $Fw.TokenEnc } catch { throw (T 'err.tokenDecrypt') }
        if (-not $tok) { throw (T 'err.token') }
        $tok
    }

    function Test-FNSFirewall {
        <#
        .SYNOPSIS
            Reads system status and the interface list: checks token, trusthost and permissions.
        #>
        param($Cfg, $Fw)
        Initialize-FNSTls $Cfg
        $token = Get-FNSToken $Fw
        $vd = @($Fw.Vdoms)[0]; if (-not $vd) { $vd = 'root' }
        Write-FNSLog (T 'log.connect' @($Fw.Name, "$($Fw.Host):$($Fw.Port)"))
        try {
            $s = Invoke-FNSApi $Fw '/api/v2/monitor/system/status' $vd $token
            [void](Invoke-FNSApi $Fw $script:FNS_Endpoints['interface'] $vd $token)
        } catch { throw (Get-FNSApiError $_) }
        $model = if ($s.results) { "$($s.results.model)" } else { '' }
        $hostname = if ($s.results) { "$($s.results.hostname)" } else { '' }
        Write-FNSLog (T 'log.status' @($Fw.Name, $model, $s.version, $s.build, $hostname))
        [pscustomobject]@{ Name = $Fw.Name; Text = ('{0} {1}' -f $model, $s.version).Trim() }
    }

    function Get-FNSFirewallRaw {
        param($Fw)
        $raw = [pscustomobject]@{
            Name = $Fw.Name; Host = $Fw.Host; Version = ''; Build = ''; Hostname = ''; Model = ''
            Vdoms = [ordered]@{}; Errors = New-Object System.Collections.Generic.List[string]; Time = Get-Date
        }
        try { $token = Get-FNSToken $Fw }
        catch { $raw.Errors.Add($_.Exception.Message); Write-FNSLog "[$($Fw.Name)] $($_.Exception.Message)" 'ERROR'; return $raw }
        $vdoms = @($Fw.Vdoms | Where-Object { $_ }); if ($vdoms.Count -eq 0) { $vdoms = @('root') }

        Write-FNSLog (T 'log.connect' @($Fw.Name, "$($Fw.Host):$($Fw.Port)"))
        try {
            $s = Invoke-FNSApi $Fw '/api/v2/monitor/system/status' $vdoms[0] $token
            $raw.Version = "$($s.version)"; $raw.Build = "$($s.build)"
            if ($s.results) { $raw.Hostname = "$($s.results.hostname)"; $raw.Model = "$($s.results.model)" }
            Write-FNSLog (T 'log.status' @($Fw.Name, $raw.Model, $raw.Version, $raw.Build, $raw.Hostname))
        } catch {
            $e = Get-FNSApiError $_
            $raw.Errors.Add("status: $e"); Write-FNSLog (T 'log.statusErr' @($Fw.Name, $e)) 'ERROR'
            return $raw
        }
        foreach ($vd in $vdoms) {
            $data = @{}
            foreach ($key in $script:FNS_Endpoints.Keys) {
                try {
                    $data[$key] = Get-FNSResults (Invoke-FNSApi $Fw $script:FNS_Endpoints[$key] $vd $token)
                    Write-FNSLog (T 'log.endpoint' @($Fw.Name, $vd, $key, $data[$key].Count))
                } catch {
                    $data[$key] = @()
                    $e = Get-FNSApiError $_
                    if ($key -in $script:FNS_Optional) { Write-FNSLog (T 'log.endpointErr' @($Fw.Name, $vd, $key, $e)) 'WARN' }
                    else { $raw.Errors.Add("$vd/$key : $e"); Write-FNSLog (T 'log.endpointErr' @($Fw.Name, $vd, $key, $e)) 'ERROR' }
                }
            }
            $raw.Vdoms[$vd] = $data
        }
        $raw
    }

    # --------------------------------------------------------------------------- inventory
    # Role:  Authoritative = the network lives here (occupies space, checked for conflicts)
    #        Declared      = VPN selectors / routes on the tunnel / policy destinations (used to compute the effective networks)
    #        Reference     = occupies space, not checked (VIP mapped IPs)
    #        Transit       = route towards another configured firewall (does not occupy space)
    #        Excluded      = blackhole route
    #        Reserved      = reserved.json
    $script:FNS_UsedRoles = @('Authoritative', 'Reference', 'Reserved')

    function Resolve-FNSAddress {
        param([string]$Name, [hashtable]$Addr, [hashtable]$Grp, [int]$Depth = 0)
        $out = New-Object System.Collections.Generic.List[object]
        if ([string]::IsNullOrWhiteSpace($Name) -or $Depth -gt 10) { return , $out }
        if ($Name -eq 'all') { $out.Add((New-Net 0 0)); return , $out }
        if ($Addr.ContainsKey($Name)) {
            $a = $Addr[$Name]
            $type = "$($a.type)"
            if ($type -in @('ipmask', 'interface-subnet', '')) {
                $n = ConvertTo-Net "$($a.subnet)"; if ($n) { $out.Add($n) }
            } elseif ($type -eq 'iprange') {
                try { foreach ($n in (ConvertFrom-Range (ConvertTo-IpInt $a.'start-ip') (ConvertTo-IpInt $a.'end-ip'))) { $out.Add($n) } } catch { }
            }
            # fqdn, geography, wildcard, dynamic: not resolvable into networks
        } elseif ($Grp.ContainsKey($Name)) {
            foreach ($m in $Grp[$Name].member) {
                if ($m -and $m.name) { foreach ($n in (Resolve-FNSAddress -Name "$($m.name)" -Addr $Addr -Grp $Grp -Depth ($Depth + 1))) { $out.Add($n) } }
            }
        }
        return , $out
    }

    function Resolve-FNSSelector {
        param($P2, [string]$Side, [hashtable]$Addr, [hashtable]$Grp)
        $out = New-Object System.Collections.Generic.List[object]
        $type = "$($P2."$Side-addr-type")"
        if (-not $type) { $type = 'subnet' }
        switch ($type) {
            'subnet' { $n = ConvertTo-Net "$($P2."$Side-subnet")"; if ($n) { $out.Add($n) } }
            'ip' { $n = ConvertTo-Net "$($P2."$Side-start-ip")"; if ($n) { $out.Add($n) } }
            'range' { try { foreach ($n in (ConvertFrom-Range (ConvertTo-IpInt $P2."$Side-start-ip") (ConvertTo-IpInt $P2."$Side-end-ip"))) { $out.Add($n) } } catch { } }
            'name' { foreach ($n in (Resolve-FNSAddress -Name "$($P2."$Side-name")" -Addr $Addr -Grp $Grp)) { $out.Add($n) } }
            default { }   # IPv6 selectors
        }
        return , $out
    }

    function Add-FNSEntry {
        param($List, $Fw, $Vdom, $Category, $Role, $Net, $Object, $Detail, $Source)
        if ($null -eq $Net -or $Net.Prefix -eq 0 -or $Net.Start -eq 0) { return }
        $List.Add([pscustomobject]@{
                Firewall = "$Fw"; Vdom = "$Vdom"; Network = $Net.Cidr; Category = $Category; Role = $Role
                Object = "$Object"; Detail = "$Detail"; Source = $Source
                Prefix = $Net.Prefix; Start = $Net.Start; End = $Net.End
            })
    }

    function Join-FNSDetail {
        param([object[]]$Parts)
        ($Parts | Where-Object { -not [string]::IsNullOrWhiteSpace("$_") }) -join '; '
    }

    function New-FNSList { , (New-Object System.Collections.Generic.List[object]) }

    function Build-FNSInventory {
        <#
        .SYNOPSIS
            Networks, VPN summary, conflicts and used space from the raw API data of every firewall.
        #>
        param($RawList, $Reservations, $Cfg)
        $entries = New-Object System.Collections.Generic.List[object]
        $vpns = New-Object System.Collections.Generic.List[object]

        # interface IPs of each firewall: a route via one of them is transit
        $fwIps = @{}
        foreach ($r in $RawList) {
            $set = New-Object 'System.Collections.Generic.HashSet[string]'
            foreach ($vd in $r.Vdoms.Keys) {
                foreach ($i in $r.Vdoms[$vd]['interface']) {
                    $ips = New-Object System.Collections.Generic.List[string]
                    if ($i.ip) { $ips.Add("$($i.ip)") }
                    foreach ($sec in $i.secondaryip) { if ($sec -and $sec.ip) { $ips.Add("$($sec.ip)") } }
                    foreach ($ipm in $ips) { $h = $ipm.Trim().Split(' ')[0]; if ($h -and $h -ne '0.0.0.0') { [void]$set.Add($h) } }
                }
            }
            $fwIps[$r.Name] = $set
        }
        $findOtherFw = {
            param([string]$Self, [string]$Gw)
            if ([string]::IsNullOrWhiteSpace($Gw) -or $Gw -eq '0.0.0.0') { return $null }
            foreach ($k in $fwIps.Keys) { if ($k -ne $Self -and $fwIps[$k].Contains($Gw)) { return $k } }
            return $null
        }

        $intfNets = New-Object System.Collections.Generic.List[object]    # interface networks (Public = WAN with a public IP)
        $publicUse = New-Object System.Collections.Generic.List[object]   # VIP extip / IP pool ranges, for PUBLIC_IP
        $vipNoPolicy = @{}
        $fwGw = @{}     # firewall -> gateway IPs (static routes, routing table, SD-WAN members)
        $fwArp = @{}    # firewall -> IP -> 'mac interface' (ARP)

        foreach ($r in $RawList) {
            $fw = $r.Name
            $vipNoPolicy[$fw] = 0
            $seenIntf = New-Object 'System.Collections.Generic.HashSet[string]'
            foreach ($vd in $r.Vdoms.Keys) {
                $d = $r.Vdoms[$vd]
                $addr = @{}; foreach ($a in $d['address']) { if ($a.name) { $addr["$($a.name)"] = $a } }
                $grp = @{}; foreach ($g in $d['addrgrp']) { if ($g.name) { $grp["$($g.name)"] = $g } }
                $p1Names = New-Object 'System.Collections.Generic.HashSet[string]'
                foreach ($p in $d['phase1']) { if ($p.name) { [void]$p1Names.Add("$($p.name)") } }

                # gateways and ARP of this firewall (used by PUBLIC_IP)
                if (-not $fwGw.ContainsKey($fw)) { $fwGw[$fw] = New-Object 'System.Collections.Generic.HashSet[long]'; $fwArp[$fw] = @{} }
                $gwTexts = New-Object System.Collections.Generic.List[string]
                foreach ($rt in $d['static']) { if ("$($rt.status)" -ne 'disable') { $gwTexts.Add("$($rt.gateway)") } }
                foreach ($rt in $d['routes']) { $gwTexts.Add("$($rt.gateway)") }
                foreach ($sd in $d['sdwan']) { foreach ($mb in $sd.members) { if ($mb) { $gwTexts.Add("$($mb.gateway)") } } }
                foreach ($g in $gwTexts) { if ($g -and $g -ne '0.0.0.0') { try { [void]$fwGw[$fw].Add([long](ConvertTo-IpInt $g)) } catch { } } }
                foreach ($a in $d['arp']) { try { $fwArp[$fw][[long](ConvertTo-IpInt "$($a.ip)")] = ("$($a.mac) $($a.interface)").Trim() } catch { } }

                # default routes: device -> gateway (a port with a public IP and a default route is a WAN)
                $defaultGw = @{}
                foreach ($rt in $d['static']) {
                    if ("$($rt.status)" -eq 'disable' -or "$($rt.blackhole)" -eq 'enable') { continue }
                    if ("$($rt.dst)" -match '^0\.0\.0\.0[ /]0' -and -not $rt.dstaddr -and $rt.device) { $defaultGw["$($rt.device)"] = "$($rt.gateway)" }
                }

                # --- interfaces
                foreach ($i in $d['interface']) {
                    if ($i.vdom -and $r.Vdoms.Keys.Count -gt 1 -and "$($i.vdom)" -ne $vd) { continue }
                    if (-not $seenIntf.Add("$($i.name)")) { continue }
                    $ips = New-Object System.Collections.Generic.List[string]
                    if ($i.ip) { $ips.Add("$($i.ip)") }
                    foreach ($sec in $i.secondaryip) { if ($sec -and $sec.ip) { $ips.Add("$($sec.ip)") } }
                    $first = $true
                    foreach ($ipm in $ips) {
                        $hostIp = $ipm.Trim().Split(' ')[0]
                        if (-not $hostIp -or $hostIp -eq '0.0.0.0') { continue }
                        $net = ConvertTo-Net $ipm
                        # tunnel with a /32 IP and a remote-ip with a mask: use the remote-ip mask
                        if ("$($i.type)" -eq 'tunnel' -and $net -and $net.Prefix -eq 32 -and $i.'remote-ip') {
                            $rm = "$($i.'remote-ip')".Trim().Split(' ')
                            if ($rm.Count -eq 2 -and $rm[1] -ne '255.255.255.255') { $n2 = ConvertTo-Net "$hostIp $($rm[1])"; if ($n2) { $net = $n2 } }
                        }
                        $isWan = $false
                        try { $isWan = (Test-FNSPublicIp (ConvertTo-IpInt $hostIp)) -and ("$($i.role)" -eq 'wan' -or $defaultGw.ContainsKey("$($i.name)")) } catch { }
                        if ($net) {
                            $intfNets.Add([pscustomobject]@{
                                    Firewall = $fw; Interface = "$($i.name)"; Start = $net.Start; End = $net.End; Prefix = $net.Prefix; Cidr = $net.Cidr
                                    HostIp = (ConvertTo-IpInt $hostIp); Public = $isWan; Gateway = "$($defaultGw["$($i.name)"])"
                                })
                        }
                        $det = Join-FNSDetail @(
                            "IP $hostIp",
                            $(if ($isWan) { 'WAN' }),
                            $(if (-not $first) { T 'det.secondary' }),
                            "type $($i.type)",
                            $(if ("$($i.type)" -eq 'vlan') { "vlan $($i.vlanid) / $($i.interface)" }),
                            $(if ($i.alias) { "alias $($i.alias)" }),
                            $(if ($i.role -and "$($i.role)" -ne 'undefined') { "role $($i.role)" }),
                            $(if ("$($i.status)" -eq 'down') { 'DOWN' }),
                            "$($i.description)"
                        )
                        Add-FNSEntry $entries $fw $vd 'Interface' 'Authoritative' $net $i.name $det 'interface'
                        $first = $false
                    }
                }

                # --- per-VPN containers: phase2 selectors, routes on the tunnel, policies to the tunnel
                $vpnSel = @{}; $vpnRt = @{}; $vpnPol = @{}; $vpnPolOpen = @{}; $vpnPolIds = @{}; $zeroSel = @{}
                foreach ($pn in $p1Names) {
                    $vpnSel[$pn] = New-FNSList; $vpnRt[$pn] = New-FNSList; $vpnPol[$pn] = New-FNSList
                    $vpnPolIds[$pn] = New-Object System.Collections.Generic.List[string]
                    $vpnPolOpen[$pn] = $false
                }

                # --- phase2 (declared: they do not occupy space)
                foreach ($p2 in $d['phase2']) {
                    $p1 = "$($p2.phase1name)"
                    if (-not $vpnSel.ContainsKey($p1)) { continue }
                    foreach ($n in (Resolve-FNSSelector -P2 $p2 -Side 'src' -Addr $addr -Grp $grp)) {
                        if ($n.Prefix -eq 0) { $zeroSel[$p1] = $true; continue }
                        Add-FNSEntry $entries $fw $vd 'VPN-Local' 'Declared' $n $p1 "phase2 $($p2.name)" 'phase2'
                    }
                    foreach ($n in (Resolve-FNSSelector -P2 $p2 -Side 'dst' -Addr $addr -Grp $grp)) {
                        if ($n.Prefix -eq 0) { $zeroSel[$p1] = $true; continue }
                        $vpnSel[$p1].Add($n)
                        Add-FNSEntry $entries $fw $vd 'VPN-Selector' 'Declared' $n $p1 "phase2 $($p2.name)" 'phase2'
                    }
                }

                # --- static routes
                foreach ($rt in $d['static']) {
                    if ("$($rt.status)" -eq 'disable') { continue }
                    $nets = New-Object System.Collections.Generic.List[object]
                    $dst = "$($rt.dst)"
                    if ($dst -and $dst -notmatch '^0\.0\.0\.0[ /]') { $n = ConvertTo-Net $dst; if ($n) { $nets.Add($n) } }
                    elseif ($rt.dstaddr) { foreach ($n in (Resolve-FNSAddress -Name "$($rt.dstaddr)" -Addr $addr -Grp $grp)) { if ($n.Prefix -gt 0) { $nets.Add($n) } } }
                    if ($nets.Count -eq 0) { continue }
                    $dev = "$($rt.device)"; $gw = "$($rt.gateway)"
                    $det = Join-FNSDetail @("seq $($rt.'seq-num')", $(if ($gw -and $gw -ne '0.0.0.0') { "via $gw" }), $(if ($dev) { "dev $dev" }), "$($rt.comment)")
                    foreach ($n in $nets) {
                        if ("$($rt.blackhole)" -eq 'enable') {
                            Add-FNSEntry $entries $fw $vd 'Blackhole' 'Excluded' $n 'blackhole' $det 'static'
                        } elseif ($dev -and $p1Names.Contains($dev)) {
                            $vpnRt[$dev].Add($n)
                            Add-FNSEntry $entries $fw $vd 'VPN-Route' 'Declared' $n $dev $det 'static'
                        } else {
                            $other = & $findOtherFw $fw $gw
                            if ($other) { Add-FNSEntry $entries $fw $vd 'Route' 'Transit' $n $dev (Join-FNSDetail @($det, (T 'det.towards' $other))) 'static' }
                            else { Add-FNSEntry $entries $fw $vd 'Route' 'Authoritative' $n $dev $det 'static' }
                        }
                    }
                }

                # --- dynamic routes (routing table)
                foreach ($rt in $d['routes']) {
                    $type = "$($rt.type)"
                    if ($type -notin @('bgp', 'ospf', 'rip', 'isis')) { continue }
                    $n = ConvertTo-Net "$($rt.ip_mask)"
                    if (-not $n -or $n.Prefix -eq 0) { continue }
                    $dev = "$($rt.interface)"; $gw = "$($rt.gateway)"
                    $det = Join-FNSDetail @($(if ($gw -and $gw -ne '0.0.0.0') { "via $gw" }), $(if ($dev) { "dev $dev" }), "distance $($rt.distance)")
                    if ($dev -and $p1Names.Contains($dev)) {
                        $vpnRt[$dev].Add($n)
                        Add-FNSEntry $entries $fw $vd 'VPN-Route' 'Declared' $n $dev $det $type
                    } else {
                        $other = & $findOtherFw $fw $gw
                        if ($other) { Add-FNSEntry $entries $fw $vd 'Route' 'Transit' $n $dev (Join-FNSDetail @($det, (T 'det.towards' $other))) $type }
                        else { Add-FNSEntry $entries $fw $vd 'Route' 'Authoritative' $n $dev $det $type }
                    }
                }

                # --- accept policies with dstintf = tunnel (also through a zone)
                $zones = @{}
                foreach ($z in $d['zone']) {
                    if (-not $z.name) { continue }
                    $members = New-Object System.Collections.Generic.List[string]
                    foreach ($zi in $z.interface) { if ($zi -and $zi.'interface-name') { $members.Add("$($zi.'interface-name')") } }
                    $zones["$($z.name)"] = $members
                }
                # scope of each tunnel for policies through a zone: its routes, or its selectors when it has no routes
                $scopeList = New-Object System.Collections.Generic.List[object]
                foreach ($pn in $p1Names) {
                    $src = if ($vpnRt[$pn].Count -gt 0) { $vpnRt[$pn] } else { $vpnSel[$pn] }
                    foreach ($iv in (Merge-Intervals $src)) { $scopeList.Add([pscustomobject]@{ Start = $iv.Start; End = $iv.End; Tunnel = $pn }) }
                }
                $scope = @($scopeList | Sort-Object Start)
                foreach ($pol in $d['policy']) {
                    if ("$($pol.status)" -eq 'disable' -or "$($pol.action)" -ne 'accept') { continue }
                    $direct = New-Object 'System.Collections.Generic.HashSet[string]'
                    $viaZone = New-Object 'System.Collections.Generic.HashSet[string]'
                    foreach ($di in $pol.dstintf) {
                        if (-not $di) { continue }
                        $nm = "$($di.name)"
                        if ($p1Names.Contains($nm)) { [void]$direct.Add($nm) }
                        if ($zones.ContainsKey($nm)) { foreach ($zm in $zones[$nm]) { if ($p1Names.Contains($zm)) { [void]$viaZone.Add($zm) } } }
                    }
                    foreach ($dn in $direct) { [void]$viaZone.Remove($dn) }
                    if ($direct.Count -eq 0 -and $viaZone.Count -eq 0) { continue }
                    # open destination: all, negate, internet-service, objects that are not networks (fqdn...)
                    $open = ("$($pol.'dstaddr-negate')" -eq 'enable') -or ("$($pol.'internet-service')" -eq 'enable')
                    $pnets = New-Object System.Collections.Generic.List[object]
                    foreach ($da in $pol.dstaddr) {
                        if (-not $da) { continue }
                        $resolved = Resolve-FNSAddress -Name "$($da.name)" -Addr $addr -Grp $grp
                        if ($resolved.Count -eq 0) { $open = $true }
                        foreach ($n in $resolved) { if ($n.Prefix -eq 0) { $open = $true } else { $pnets.Add($n) } }
                    }
                    $polId = "#$($pol.policyid)"
                    $polText = Join-FNSDetail @("policy $polId", "$($pol.name)", $(if ($open) { T 'det.openDst' }))
                    # dstintf = the tunnel itself: every destination counts
                    foreach ($t in $direct) {
                        $vpnPolIds[$t].Add($polId)
                        if ($open) { $vpnPolOpen[$t] = $true }
                        foreach ($n in $pnets) {
                            $vpnPol[$t].Add($n)
                            Add-FNSEntry $entries $fw $vd 'VPN-Policy' 'Declared' $n $t $polText 'policy'
                        }
                    }
                    # dstintf = a zone: a destination counts only for the tunnels whose scope it overlaps
                    if ($viaZone.Count -gt 0) {
                        if ($open) { foreach ($t in $viaZone) { $vpnPolIds[$t].Add($polId); $vpnPolOpen[$t] = $true } }
                        $matched = New-Object 'System.Collections.Generic.HashSet[string]'
                        foreach ($n in $pnets) {
                            foreach ($sc in $scope) {
                                if ($sc.Start -gt $n.End) { break }
                                if ($sc.End -lt $n.Start -or -not $viaZone.Contains($sc.Tunnel)) { continue }
                                $key = "$($sc.Tunnel)|$($n.Cidr)"
                                if (-not $matched.Add($key)) { continue }
                                $vpnPol[$sc.Tunnel].Add($n)
                                Add-FNSEntry $entries $fw $vd 'VPN-Policy' 'Declared' $n $sc.Tunnel (Join-FNSDetail @($polText, "zone")) 'policy'
                                if (-not $open -and -not $vpnPolIds[$sc.Tunnel].Contains($polId)) { $vpnPolIds[$sc.Tunnel].Add($polId) }
                            }
                        }
                    }
                }

                # --- VIP (with the accept policies that use them, directly or through a VIP group)
                $vipGrp = @{}; foreach ($vg in $d['vipgrp']) { if ($vg.name) { $vipGrp["$($vg.name)"] = $vg } }
                $vipPol = @{}
                foreach ($pol in $d['policy']) {
                    if ("$($pol.status)" -eq 'disable' -or "$($pol.action)" -ne 'accept') { continue }
                    foreach ($da in $pol.dstaddr) {
                        if (-not $da) { continue }
                        $vnames = New-Object System.Collections.Generic.List[string]
                        $vnames.Add("$($da.name)")
                        if ($vipGrp.ContainsKey("$($da.name)")) { foreach ($mm in $vipGrp["$($da.name)"].member) { if ($mm -and $mm.name) { $vnames.Add("$($mm.name)") } } }
                        foreach ($vn in $vnames) {
                            if (-not $vipPol.ContainsKey($vn)) { $vipPol[$vn] = New-Object System.Collections.Generic.List[string] }
                            if (-not $vipPol[$vn].Contains("#$($pol.policyid)")) { $vipPol[$vn].Add("#$($pol.policyid)") }
                        }
                    }
                }
                foreach ($v in $d['vip']) {
                    if ("$($v.type)" -eq 'fqdn') { continue }
                    $vname = "$($v.name)"
                    $mappedList = New-Object System.Collections.Generic.List[string]
                    foreach ($m in $v.mappedip) { if ($m -and $m.range) { $mappedList.Add("$($m.range)") } }
                    $mapped = $mappedList -join ','
                    $nat = if ("$($v.portforward)" -eq 'enable') { "$($v.protocol) $($v.extport) -> $($mapped):$($v.mappedport)" } else { "-> $mapped" }
                    $pols = if ($vipPol.ContainsKey($vname)) { $vipPol[$vname] -join ', ' } else { '' }
                    if (-not $pols) { $vipNoPolicy[$fw]++ }
                    $vipDet = Join-FNSDetail @("extip $($v.extip)", "extintf $($v.extintf)", $nat, $(if ($pols) { "policy $pols" } else { T 'det.noPolicy' }))
                    $extNets = ConvertFrom-RangeText "$($v.extip)"
                    if ("$($v.extip)" -match '^0\.0\.0\.0$') {
                        # extip 0.0.0.0: the IP of the external interface
                        $extNets = New-Object System.Collections.Generic.List[object]
                        foreach ($x in $intfNets) { if ($x.Firewall -eq $fw -and $x.Interface -eq "$($v.extintf)") { $extNets.Add((New-Net $x.HostIp 32)) } }
                    }
                    foreach ($n in $extNets) {
                        Add-FNSEntry $entries $fw $vd 'VIP' 'Authoritative' $n $vname $vipDet 'vip extip'
                        $publicUse.Add([pscustomobject]@{ Firewall = $fw; Start = $n.Start; End = $n.End; Kind = 'vip'; Name = $vname; Detail = $nat; Policies = $pols; Extintf = "$($v.extintf)" })
                    }
                    foreach ($m in $v.mappedip) {
                        if (-not $m) { continue }
                        foreach ($n in (ConvertFrom-RangeText "$($m.range)")) {
                            Add-FNSEntry $entries $fw $vd 'VIP' 'Reference' $n $v.name "mappedip $($m.range)" 'vip mappedip'
                        }
                    }
                }

                # --- IP pools
                foreach ($ipp in $d['ippool']) {
                    try {
                        foreach ($n in (ConvertFrom-Range (ConvertTo-IpInt $ipp.startip) (ConvertTo-IpInt $ipp.endip))) {
                            Add-FNSEntry $entries $fw $vd 'IP Pool' 'Authoritative' $n $ipp.name "$($ipp.startip)-$($ipp.endip); type $($ipp.type)" 'ippool'
                            $publicUse.Add([pscustomobject]@{ Firewall = $fw; Start = $n.Start; End = $n.End; Kind = 'ippool'; Name = "$($ipp.name)"; Detail = "type $($ipp.type)"; Policies = ''; Extintf = '' })
                        }
                    } catch { }
                }

                # --- effective networks of each VPN = selectors ∩ routes on the tunnel ∩ policy destinations
                foreach ($p in $d['phase1']) {
                    $name = "$($p.name)"
                    $sel = $vpnSel[$name]; $rts = $vpnRt[$name]; $pols = $vpnPol[$name]
                    $notes = New-Object System.Collections.Generic.List[string]
                    $method = New-Object System.Collections.Generic.List[string]
                    $noRoute = $false; $noPolicy = $false
                    if ($zeroSel.ContainsKey($name)) { $notes.Add((T 'note.zeroSel')) }

                    if ($sel.Count -gt 0 -and $rts.Count -gt 0) {
                        $eff = Get-NetIntersection $sel $rts; $method.Add('selector'); $method.Add('route')
                        [int64]$outside = (Get-NetTotal $rts) - (Get-NetTotal (Get-NetIntersection $rts $sel))
                        if ($outside -gt 0) { $notes.Add((T 'note.routeOutside' $outside)) }
                    } elseif ($rts.Count -gt 0) {
                        $eff = Get-NetUnion $rts; $method.Add('route')
                    } elseif ($sel.Count -gt 0) {
                        $eff = Get-NetUnion $sel; $method.Add('selector'); $noRoute = $true
                        $notes.Add((T 'note.noRoute'))
                    } else {
                        $eff = New-Object System.Collections.Generic.List[object]
                    }
                    if ($vpnPolIds[$name].Count -eq 0) {
                        if ($eff.Count -gt 0) { $notes.Add((T 'note.noPolicy')); $noPolicy = $true }
                    } elseif (-not $vpnPolOpen[$name] -and $pols.Count -gt 0 -and $eff.Count -gt 0) {
                        $eff = Get-NetIntersection $eff $pols; $method.Add('policy')
                    }
                    $methodText = $method -join ' + '
                    foreach ($n in $eff) { Add-FNSEntry $entries $fw $vd 'VPN-Remote' 'Authoritative' $n $name (T 'det.effective' $methodText) 'computed' }

                    $peer = switch ("$($p.type)") {
                        'dynamic' { 'dialup' }
                        'ddns' { "$($p.'remotegw-ddns')" }
                        default { "$($p.'remote-gw')" }
                    }
                    $effText = New-Object System.Collections.Generic.List[string]; foreach ($n in $eff) { $effText.Add($n.Cidr) }
                    $selText = New-Object System.Collections.Generic.List[string]; foreach ($n in (Get-NetUnion $sel)) { $selText.Add($n.Cidr) }
                    $rtText = New-Object System.Collections.Generic.List[string]; foreach ($n in (Get-NetUnion $rts)) { $rtText.Add($n.Cidr) }
                    $polIds = @($vpnPolIds[$name] | Sort-Object -Unique)
                    $p2Count = 0; foreach ($p2 in $d['phase2']) { if ("$($p2.phase1name)" -eq $name) { $p2Count++ } }
                    $vpns.Add([pscustomobject]@{
                            Firewall = $fw; Vdom = $vd; VPN = $name; Peer = $peer; Interface = "$($p.interface)"; Phase2 = $p2Count
                            EffectiveNetworks = ($effText -join ', '); NumEffective = $effText.Count; Method = $methodText
                            Selectors = ($selText -join ', '); Routes = ($rtText -join ', '); Policies = ($polIds -join ', ')
                            LocalSelectors = ''; Notes = ($notes -join '; '); Comment = "$($p.comments)"
                            NoRoute = $noRoute; NoPolicy = $noPolicy
                        })
                }
            }
        }

        # --- VIP / IP pool inside an internal (non WAN) interface network of the same firewall: obvious, not listed
        $kept = New-Object System.Collections.Generic.List[object]
        foreach ($e in $entries) {
            if ($e.Category -in @('VIP', 'IP Pool')) {
                $inside = $false
                foreach ($x in $intfNets) { if (-not $x.Public -and $x.Firewall -eq $e.Firewall -and $x.Start -le $e.Start -and $x.End -ge $e.End) { $inside = $true; break } }
                if ($inside) { continue }
            }
            $kept.Add($e)
        }
        $entries = $kept

        # --- dedup (same network seen twice for the same object)
        $dedup = New-Object System.Collections.Generic.List[object]
        $idx = @{}
        foreach ($e in $entries) {
            $k = '{0}|{1}|{2}|{3}|{4}|{5}' -f $e.Firewall, $e.Vdom, $e.Category, $e.Role, $e.Network, $e.Object
            if ($idx.ContainsKey($k)) {
                $x = $idx[$k]
                if ($x.Source -notlike "*$($e.Source)*") { $x.Source = "$($x.Source), $($e.Source)" }
                if ($e.Detail -and $x.Detail -notlike "*$($e.Detail)*") { $x.Detail = "$($x.Detail) | $($e.Detail)" }
            } else { $idx[$k] = $e; $dedup.Add($e) }
        }

        # --- reservations
        foreach ($res in $Reservations) {
            $n = ConvertTo-Net "$($res.Cidr)"
            if ($n) { Add-FNSEntry $dedup '(reserved)' '' 'Reserved' 'Reserved' $n $res.Note (Join-FNSDetail @("$($res.Created)", "$($res.By)")) 'reserved.json' }
        }
        $sorted = @($dedup | Sort-Object Start, Prefix, Firewall)

        # --- local selectors per VPN
        foreach ($v in $vpns) {
            $loc = New-Object System.Collections.Generic.List[string]
            foreach ($e in $sorted) {
                if ($e.Category -eq 'VPN-Local' -and $e.Firewall -eq $v.Firewall -and $e.Vdom -eq $v.Vdom -and $e.Object -eq $v.VPN -and -not $loc.Contains($e.Network)) { $loc.Add($e.Network) }
            }
            $v.LocalSelectors = $loc -join ', '
        }

        # --- conflicts between different firewalls
        $conflicts = New-Object System.Collections.Generic.List[object]
        $auth = @($sorted | Where-Object { $_.Role -in @('Authoritative', 'Reserved') })
        for ($i = 0; $i -lt $auth.Count; $i++) {
            $ea = $auth[$i]
            for ($j = $i + 1; $j -lt $auth.Count -and $auth[$j].Start -le $ea.End; $j++) {
                $eb = $auth[$j]
                if ($ea.Firewall -eq $eb.Firewall) { continue }
                if ($ea.Role -eq 'Reserved' -or $eb.Role -eq 'Reserved') {
                    if ($ea.Role -eq $eb.Role) { $sev = 'Conflict'; $note = T 'conf.resBoth' } else { $sev = 'Info'; $note = T 'conf.resNow' }
                } elseif ($ea.Category -eq 'Interface' -and $eb.Category -eq 'Interface' -and $ea.Network -eq $eb.Network) {
                    $sev = 'Info'; $note = T 'conf.shared'
                } else {
                    $sev = 'Conflict'
                    $note = if ($ea.Network -eq $eb.Network) { T 'conf.same' } else { T 'conf.overlap' }
                }
                $conflicts.Add([pscustomobject]@{
                        Severity = $sev
                        NetworkA = $ea.Network; FirewallA = $ea.Firewall; TargetA = (Join-FNSDetail @("$($ea.Category) $($ea.Object)", $ea.Detail))
                        NetworkB = $eb.Network; FirewallB = $eb.Firewall; TargetB = (Join-FNSDetail @("$($eb.Category) $($eb.Object)", $eb.Detail))
                        Note = $note; Start = $ea.Start; End = $ea.End
                    })
            }
        }

        # --- used space
        $usedList = New-Object System.Collections.Generic.List[object]
        foreach ($e in $sorted) { if ($e.Role -in $script:FNS_UsedRoles) { $usedList.Add($e) } }
        $merged = Merge-Intervals $usedList
        $starts = New-Object 'int64[]' $merged.Count
        $ends = New-Object 'int64[]' $merged.Count
        for ($i = 0; $i -lt $merged.Count; $i++) { $starts[$i] = $merged[$i].Start; $ends[$i] = $merged[$i].End }

        $fwInfo = New-Object System.Collections.Generic.List[object]
        foreach ($r in $RawList) {
            $fwInfo.Add([pscustomobject]@{
                    Firewall = $r.Name; Host = $r.Host; Model = $r.Model; Hostname = $r.Hostname; Version = $r.Version; Build = $r.Build
                    Collected = $r.Time; Errors = $r.Errors.Count; ErrorText = ($r.Errors -join ' | ')
                })
        }
        $resCount = 0; foreach ($res in $Reservations) { $resCount++ }

        # --- PUBLIC_IP: every address of the WAN networks, and public VIP / IP pool addresses outside them
        $publicRows = New-Object System.Collections.Generic.List[object]
        $makeRow = {
            param([string]$FwName, [string]$Intf, [string]$NetText, [int64]$Addr, $Wan)
            $kinds = New-Object System.Collections.Generic.List[string]
            $objs = New-Object System.Collections.Generic.List[string]
            $dets = New-Object System.Collections.Generic.List[string]
            $pols = New-Object System.Collections.Generic.List[string]
            if ($Wan -and $Wan.Prefix -le 30 -and $Addr -eq $Wan.Start) { $kinds.Add((T 'pub.network')) }
            elseif ($Wan -and $Wan.Prefix -le 30 -and $Addr -eq $Wan.End) { $kinds.Add((T 'pub.broadcast')) }
            foreach ($x in $intfNets) { if ($x.Firewall -eq $FwName -and $x.HostIp -eq $Addr) { $kinds.Add((T 'pub.interface')); $objs.Add($x.Interface) } }
            if ($fwGw.ContainsKey($FwName) -and $fwGw[$FwName].Contains([long]$Addr)) { $kinds.Add((T 'pub.gateway')) }
            foreach ($u in $publicUse) {
                if ($u.Firewall -ne $FwName -or $u.Start -gt $Addr -or $u.End -lt $Addr) { continue }
                $k = if ($u.Kind -eq 'vip') { T 'pub.vip' } else { T 'pub.ippool' }
                if (-not $kinds.Contains($k)) { $kinds.Add($k) }
                $objs.Add($u.Name)
                if ($u.Detail) { $dets.Add("$($u.Name): $($u.Detail)") }
                if ($u.Kind -eq 'vip') { $pols.Add($(if ($u.Policies) { $u.Policies } else { "$($u.Name): $(T 'det.noPolicy')" })) }
            }
            if ($fwArp.ContainsKey($FwName) -and $fwArp[$FwName].ContainsKey([long]$Addr)) {
                if ($kinds.Count -eq 0) { $kinds.Add((T 'pub.arp')) }
                $dets.Add("ARP $($fwArp[$FwName][[long]$Addr])")
            }
            $free = ($kinds.Count -eq 0)
            if ($free) { $kinds.Add((T 'pub.free')) }
            [pscustomobject]@{
                Firewall = $FwName; Interface = $Intf; Network = $NetText; IP = (ConvertFrom-IpInt $Addr); Usage = ($kinds -join ' + ')
                Objects = ($objs -join ', '); Detail = ($dets -join ' | '); Policies = ($pols -join '; ')
                _Start = [double]$Addr; _End = [double]$Addr; _Free = $(if ($free) { 'Y' } else { '' })
            }
        }
        foreach ($w in @($intfNets | Where-Object { $_.Public } | Sort-Object Firewall, Start)) {
            if (($w.End - $w.Start + 1) -gt 1024) {
                $publicRows.Add([pscustomobject]@{ Firewall = $w.Firewall; Interface = $w.Interface; Network = $w.Cidr; IP = ''; Usage = (T 'pub.tooLarge'); Objects = ''; Detail = ''; Policies = ''; _Start = [double]$w.Start; _End = [double]$w.End; _Free = '' })
                continue
            }
            for ([int64]$a = $w.Start; $a -le $w.End; $a++) { $publicRows.Add((& $makeRow $w.Firewall $w.Interface $w.Cidr $a $w)) }
        }
        $seenPub = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($u in @($publicUse | Sort-Object Firewall, Start)) {
            if (-not (Test-FNSPublicIp $u.Start)) { continue }
            $covered = $false
            foreach ($x in $intfNets) { if ($x.Public -and $x.Firewall -eq $u.Firewall -and $x.Start -le $u.Start -and $x.End -ge $u.End) { $covered = $true; break } }
            if ($covered -or ($u.End - $u.Start) -gt 255) { continue }
            for ([int64]$a = $u.Start; $a -le $u.End; $a++) {
                if (-not $seenPub.Add("$($u.Firewall)|$a")) { continue }
                $publicRows.Add((& $makeRow $u.Firewall $u.Extintf (T 'pub.routed') $a $null))
            }
        }

        [pscustomobject]@{
            Generated    = Get-Date
            Entries      = $sorted
            Vpns         = @($vpns | Sort-Object Firewall, VPN)
            Conflicts    = @($conflicts | Sort-Object @{ Expression = { if ($_.Severity -eq 'Conflict') { 0 } else { 1 } } }, Start)
            UsedStarts   = $starts
            UsedEnds     = $ends
            Pools        = Get-PoolNets $Cfg
            Discouraged  = Get-DiscouragedNets $Cfg
            Firewalls    = $fwInfo.ToArray()
            Reservations = $resCount
            PublicRows   = $publicRows.ToArray()
            VipNoPolicy  = $vipNoPolicy
        }
    }


    # --------------------------------------------------------------------------- extras: VPN status and parameters, hosts, subnet usage, cleanup, health
    function ConvertFrom-FNSEpoch {
        param($Value)
        $n = 0.0
        if ($null -eq $Value -or -not [double]::TryParse("$Value", [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n) -or $n -le 0) { return $null }
        if ($n -gt 100000000000) { $n = $n / 1000 }   # milliseconds
        [DateTimeOffset]::FromUnixTimeSeconds([int64]$n).LocalDateTime
    }

    function ConvertTo-FNSNumber {
        param($Value)
        $n = 0.0
        if ($null -ne $Value -and [double]::TryParse("$Value", [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
        0.0
    }

    function Get-FNSNames {
        # names of a FortiOS multi-value field ([{name: ...}, ...]) joined with commas
        param($Items)
        $out = New-Object System.Collections.Generic.List[string]
        foreach ($it in $Items) { if ($it -and $it.name) { $out.Add("$($it.name)") } }
        $out -join ','
    }

    function Add-FNSHealthRows {
        # license status: every object with "expires" or "status", one level of nesting (e.g. forticare.support.*)
        param($List, [string]$Fw, [string]$Prefix, $Obj, [int]$Depth, [int]$WarnDays)
        foreach ($prop in $Obj.PSObject.Properties) {
            $val = $prop.Value
            if (-not ($val -is [System.Management.Automation.PSCustomObject])) { continue }
            $name = if ($Prefix) { "$Prefix / $($prop.Name)" } else { $prop.Name }
            $status = "$($val.status)"
            $exp = ConvertFrom-FNSEpoch $val.expires
            if (($exp -or $status) -and $status -notin @('no_license', 'disabled', 'not_licensed')) {
                $days = $null; $state = (T 'hl.ok'); $color = ''
                if ($exp) {
                    $days = [math]::Floor(($exp - (Get-Date)).TotalDays)
                    if ($days -lt 0) { $state = T 'hl.expired'; $color = 'red' }
                    elseif ($days -le $WarnDays) { $state = T 'hl.warning'; $color = 'amber' }
                } elseif ($status -match 'expired') { $state = T 'hl.expired'; $color = 'red' }
                $List.Add([pscustomobject]@{
                        Firewall = $Fw; Item = (T 'hl.license' $name); Value = $status
                        Expires = $(if ($exp) { $exp.ToString('yyyy-MM-dd') } else { '' }); DaysLeft = $(if ($null -ne $days) { [double]$days } else { $null })
                        Status = $state; _Color = $color
                    })
            }
            if ($Depth -lt 1) { Add-FNSHealthRows -List $List -Fw $Fw -Prefix $name -Obj $val -Depth ($Depth + 1) -WarnDays $WarnDays }
        }
    }

    function Build-FNSExtras {
        <#
        .SYNOPSIS
            Adds to the inventory: VPN status / IKE parameters, hosts (ARP + DHCP), subnet usage, cleanup and health rows.
        #>
        param($RawList, $Inv, $Cfg)
        $hosts = New-Object System.Collections.Generic.List[object]
        $subnets = New-Object System.Collections.Generic.List[object]
        $cleanup = New-Object System.Collections.Generic.List[object]
        $health = New-Object System.Collections.Generic.List[object]
        $objConf = New-Object System.Collections.Generic.List[object]
        $nameVals = @{}   # address name -> firewall -> value (same name, different value)
        $groupNo = 0
        $unusedDays = [int]$Cfg.UnusedDays; if ($unusedDays -le 0) { $unusedDays = 90 }
        $warnDays = [int]$Cfg.ExpiryWarnDays; if ($warnDays -le 0) { $warnDays = 60 }
        $now = Get-Date
        $defaultObjects = @('all', 'none', 'FIREWALL_AUTH_PORTAL_ADDRESS', 'SSLVPN_TUNNEL_ADDR1', 'FABRIC_DEVICE')

        foreach ($r in $RawList) {
            $fw = $r.Name
            $ifNets = @($Inv.Entries | Where-Object { $_.Firewall -eq $fw -and $_.Category -eq 'Interface' })
            $hostMap = @{}
            $addHost = {
                param([string]$IpText, [string]$Mac, [string]$HostName, [string]$Intf, [string]$Source, [string]$Lease)
                $ipInt = $null
                try { $ipInt = ConvertTo-IpInt $IpText } catch { return }
                $hk = "$ipInt"
                if (-not $hostMap.ContainsKey($hk)) {
                    $hostMap[$hk] = [pscustomobject]@{ IpInt = $ipInt; IP = $IpText; MAC = ''; Hostname = ''; Interface = ''; Sources = (New-Object System.Collections.Generic.List[string]); Lease = '' }
                }
                $h = $hostMap[$hk]
                if ($Mac -and -not $h.MAC) { $h.MAC = $Mac.ToLower() }
                if ($HostName -and -not $h.Hostname) { $h.Hostname = $HostName }
                if ($Intf -and -not $h.Interface) { $h.Interface = $Intf }
                if (-not $h.Sources.Contains($Source)) { $h.Sources.Add($Source) }
                if ($Lease) { $h.Lease = $Lease }
            }
            $dhcpServers = New-Object System.Collections.Generic.List[object]
            $firstVd = $true

            foreach ($vd in $r.Vdoms.Keys) {
                $d = $r.Vdoms[$vd]

                # --- VPN status (monitor/vpn/ipsec) and IKE parameters
                $status = @{}
                foreach ($t in $d['ipsec']) {
                    $p1 = if ($t.parent) { "$($t.parent)" } else { "$($t.name)" }
                    if (-not $status.ContainsKey($p1)) { $status[$p1] = @{ Up = 0; Total = 0; In = 0.0; Out = 0.0; Inst = 0 } }
                    $st = $status[$p1]
                    if ($t.parent) { $st.Inst++ }
                    foreach ($px in $t.proxyid) { if (-not $px) { continue }; $st.Total++; if ("$($px.status)" -eq 'up') { $st.Up++ } }
                    $st.In += (ConvertTo-FNSNumber $t.incoming_bytes); $st.Out += (ConvertTo-FNSNumber $t.outgoing_bytes)
                }
                $hasMon = ($d['ipsec'].Count -gt 0)
                $p1map = @{}; foreach ($p in $d['phase1']) { $p1map["$($p.name)"] = $p }
                foreach ($v in $Inv.Vpns) {
                    if ($v.Firewall -ne $fw -or $v.Vdom -ne $vd) { continue }
                    $p = $p1map[$v.VPN]
                    $st = $status[$v.VPN]
                    $state = ''; $text = ''; $color = ''; $p2up = ''; $traffic = ''
                    if ($hasMon) {
                        if ($p -and "$($p.type)" -eq 'dynamic') {
                            $n = if ($st) { $st.Inst } else { 0 }
                            $state = 'dialup'; $text = T 'vpn.dialup' $n
                        } elseif (-not $st -or $st.Up -eq 0) { $state = 'down'; $text = T 'vpn.down'; $color = 'red' }
                        elseif ($st.Up -lt $st.Total) { $state = 'partial'; $text = T 'vpn.partial'; $color = 'amber' }
                        else { $state = 'up'; $text = T 'vpn.up' }
                        if ($st) {
                            $p2up = "$($st.Up)/$($st.Total)"
                            $traffic = ('{0:N1} / {1:N1}' -f ($st.In / 1MB), ($st.Out / 1MB))
                        }
                    }
                    $ike = ''; $p1Text = ''; $p2Text = ''
                    if ($p) {
                        $ike = "v$($p.'ike-version')"
                        $p1Text = Join-FNSDetail @("$($p.proposal)", "dh $($p.dhgrp)", "keylife $($p.keylife)s", $(if ("$($p.'ike-version')" -eq '1') { "mode $($p.mode)" }), $(if ($p.'dpd') { "dpd $($p.dpd)" }), $(if ($p.localid) { "localid $($p.localid)" }), $(if ($p.peerid) { "peerid $($p.peerid)" }))
                        $p2List = New-Object System.Collections.Generic.List[string]
                        foreach ($p2 in $d['phase2']) {
                            if ("$($p2.phase1name)" -ne $v.VPN) { continue }
                            $p2List.Add(("{0}: {1}" -f $p2.name, (Join-FNSDetail @("$($p2.proposal)", "pfs $($p2.pfs)", $(if ("$($p2.pfs)" -eq 'enable') { "dh $($p2.dhgrp)" }), "keylife $($p2.keylifeseconds)s"))))
                        }
                        $p2Text = $p2List -join ' | '
                    }
                    foreach ($pair in @(@('State', $state), @('Status', $text), @('Phase2Up', $p2up), @('TrafficMB', $traffic), @('IKE', $ike), @('Phase1', $p1Text), @('Phase2Params', $p2Text), @('_Color', $color))) {
                        $v | Add-Member -NotePropertyName $pair[0] -NotePropertyValue $pair[1] -Force
                    }
                }

                # --- hosts: ARP, DHCP leases, DHCP reservations
                foreach ($a in $d['arp']) { & $addHost "$($a.ip)" "$($a.mac)" '' "$($a.interface)" 'ARP' '' }
                foreach ($l in $d['dhcpleases']) {
                    $exp = ConvertFrom-FNSEpoch $l.expire_time
                    $src = if ("$($l.reserved)" -eq 'True') { 'DHCP reserved' } else { 'DHCP lease' }
                    & $addHost "$($l.ip)" "$($l.mac)" "$($l.hostname)" "$($l.interface)" $src $(if ($exp) { $exp.ToString('yyyy-MM-dd HH:mm') } else { '' })
                }
                foreach ($srv in $d['dhcpserver']) {
                    if ("$($srv.status)" -eq 'disable') { continue }
                    $dhcpServers.Add($srv)
                    foreach ($ra in $srv.'reserved-address') { if ($ra -and $ra.ip) { & $addHost "$($ra.ip)" "$($ra.mac)" "$($ra.description)" "$($srv.interface)" 'DHCP reserved' '' } }
                }

                # --- cleanup: policies
                $stats = @{}; foreach ($ps in $d['policystats']) { if ($null -ne $ps.policyid) { $stats["$($ps.policyid)"] = $ps } }
                foreach ($pol in $d['policy']) {
                    $id = "$($pol.policyid)"
                    $pname = "#$id $($pol.name)".Trim()
                    $pdet = Join-FNSDetail @("$(Get-FNSNames $pol.srcintf) -> $(Get-FNSNames $pol.dstintf)", "$(Get-FNSNames $pol.srcaddr) -> $(Get-FNSNames $pol.dstaddr)", "$($pol.action)")
                    if ("$($pol.status)" -eq 'disable') { $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.polDisabled'); Object = $pname; Detail = $pdet }); continue }
                    if (-not $stats.ContainsKey($id)) { continue }
                    $s = $stats[$id]
                    $hits = ConvertTo-FNSNumber $s.hit_count
                    $last = ConvertFrom-FNSEpoch $s.last_used
                    if ($hits -eq 0 -and -not $last) { $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.polNoHit'); Object = $pname; Detail = $pdet }) }
                    elseif ($last -and ($now - $last).TotalDays -gt $unusedDays) {
                        $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.polOld' $unusedDays); Object = $pname; Detail = (Join-FNSDetail @((T 'cl.lastUsed' $last.ToString('yyyy-MM-dd')), $pdet)) })
                    }
                }

                # --- cleanup: address objects, groups and VIPs not referenced
                $ref = New-Object 'System.Collections.Generic.HashSet[string]'
                foreach ($pol in $d['policy']) { foreach ($fld in 'srcaddr', 'dstaddr') { foreach ($o in $pol.$fld) { if ($o -and $o.name) { [void]$ref.Add("$($o.name)") } } } }
                foreach ($g in $d['addrgrp']) { foreach ($m in $g.member) { if ($m -and $m.name) { [void]$ref.Add("$($m.name)") } } }
                foreach ($vg in $d['vipgrp']) { if ($ref.Contains("$($vg.name)")) { foreach ($m in $vg.member) { if ($m -and $m.name) { [void]$ref.Add("$($m.name)") } } } }
                foreach ($rt in $d['static']) { if ($rt.dstaddr) { [void]$ref.Add("$($rt.dstaddr)") } }
                foreach ($p2 in $d['phase2']) { foreach ($fld in 'src-name', 'dst-name') { if ($p2.$fld) { [void]$ref.Add("$($p2.$fld)") } } }
                $ipTypes = @{}
                foreach ($a in $d['address']) {
                    $ipTypes["$($a.name)"] = ("$($a.type)" -in @('ipmask', 'iprange'))
                    if ("$($a.type)" -notin @('ipmask', 'iprange') -or "$($a.name)" -in $defaultObjects -or $ref.Contains("$($a.name)")) { continue }
                    $val = if ("$($a.type)" -eq 'iprange') { "$($a.'start-ip')-$($a.'end-ip')" } else { "$($a.subnet)" }
                    $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.addrUnused'); Object = "$($a.name)"; Detail = $val })
                }
                foreach ($g in $d['addrgrp']) {
                    if ($ref.Contains("$($g.name)")) { continue }
                    $members = @($g.member | Where-Object { $_ -and $_.name })
                    if (-not $members.Count) { continue }
                    $onlyIp = $true; foreach ($m in $members) { if (-not $ipTypes["$($m.name)"]) { $onlyIp = $false } }
                    if (-not $onlyIp) { continue }   # default groups (fqdn, geography...) are skipped
                    $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.grpUnused'); Object = "$($g.name)"; Detail = (Get-FNSNames $g.member) })
                }
                foreach ($v in $d['vip']) {
                    if ($ref.Contains("$($v.name)")) { continue }
                    $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.vipUnused'); Object = "$($v.name)"; Detail = "extip $($v.extip) -> $(@($v.mappedip | Where-Object { $_ } | ForEach-Object { $_.range }) -join ',')" })
                }

                # --- cleanup: static routes towards a tunnel that is down
                if ($hasMon) {
                    foreach ($rt in $d['static']) {
                        if ("$($rt.status)" -eq 'disable' -or -not $rt.device) { continue }
                        $dev = "$($rt.device)"
                        if (-not $p1map.ContainsKey($dev) -or "$($p1map[$dev].type)" -eq 'dynamic') { continue }
                        $st = $status[$dev]
                        if (-not $st -or $st.Up -eq 0) { $cleanup.Add([pscustomobject]@{ Firewall = $fw; VDOM = $vd; Type = (T 'cl.routeDown'); Object = "seq $($rt.'seq-num')"; Detail = "$($rt.dst) dev $dev" }) }
                    }
                }

                # --- OBJECT_CONFLICTS: same value with different names, with the references of each name
                $refs = @{}
                $addRef = { param([string]$Name, [string]$Where) if (-not $Name) { return }; if (-not $refs.ContainsKey($Name)) { $refs[$Name] = New-Object System.Collections.Generic.List[string] }; if (-not $refs[$Name].Contains($Where)) { $refs[$Name].Add($Where) } }
                foreach ($pol in $d['policy']) {
                    foreach ($o in $pol.srcaddr) { if ($o) { & $addRef "$($o.name)" "policy #$($pol.policyid) src" } }
                    foreach ($o in $pol.dstaddr) { if ($o) { & $addRef "$($o.name)" "policy #$($pol.policyid) dst" } }
                }
                foreach ($g in $d['addrgrp']) { foreach ($m in $g.member) { if ($m) { & $addRef "$($m.name)" "group $($g.name)" } } }
                foreach ($vg in $d['vipgrp']) { foreach ($m in $vg.member) { if ($m) { & $addRef "$($m.name)" "vipgrp $($vg.name)" } } }
                foreach ($rt in $d['static']) { if ($rt.dstaddr) { & $addRef "$($rt.dstaddr)" "route seq $($rt.'seq-num')" } }
                foreach ($p2 in $d['phase2']) { foreach ($fld in 'src-name', 'dst-name') { if ($p2.$fld) { & $addRef "$($p2.$fld)" "phase2 $($p2.name)" } } }

                $clusters = @{}
                $addCluster = { param([string]$Kind, [string]$Value, [string]$Name) $ck = "$Kind|$Value"; if (-not $clusters.ContainsKey($ck)) { $clusters[$ck] = New-Object System.Collections.Generic.List[string] }; if (-not $clusters[$ck].Contains($Name)) { $clusters[$ck].Add($Name) } }
                foreach ($a in $d['address']) {
                    $an = "$($a.name)"
                    if (-not $an -or $an -in $defaultObjects) { continue }
                    $value = switch ("$($a.type)") {
                        'ipmask' { $n = ConvertTo-Net "$($a.subnet)"; if ($n) { $n.Cidr } else { '' } }
                        'iprange' { "$($a.'start-ip')-$($a.'end-ip')" }
                        'fqdn' { "fqdn $("$($a.fqdn)".ToLower())" }
                        'wildcard-fqdn' { "wildcard $("$($a.'wildcard-fqdn')".ToLower())" }
                        'geography' { "geo $($a.country)" }
                        default { '' }
                    }
                    if (-not $value) { continue }
                    & $addCluster 'address' $value $an
                    if (-not $nameVals.ContainsKey($an)) { $nameVals[$an] = @{} }
                    $nameVals[$an]["$fw|$vd"] = $value
                }
                foreach ($g in $d['addrgrp']) {
                    $members = @($g.member | Where-Object { $_ -and $_.name } | ForEach-Object { "$($_.name)" } | Sort-Object)
                    if ($members.Count) { & $addCluster 'addrgrp' ($members -join ', ') "$($g.name)" }
                }
                foreach ($v in $d['vip']) {
                    $mapped = @($v.mappedip | Where-Object { $_ } | ForEach-Object { "$($_.range)" }) -join ','
                    $value = "$($v.extip) $($v.extintf) -> $mapped"
                    if ("$($v.portforward)" -eq 'enable') { $value += " $($v.protocol) $($v.extport)->$($v.mappedport)" }
                    & $addCluster 'vip' $value "$($v.name)"
                }
                $issues = @{ address = (T 'oc.dupAddr'); addrgrp = (T 'oc.dupGrp'); vip = (T 'oc.dupVip') }
                foreach ($ck in ($clusters.Keys | Sort-Object)) {
                    $names = $clusters[$ck]
                    if ($names.Count -lt 2) { continue }
                    $kind = $ck.Split('|')[0]; $value = $ck.Substring($kind.Length + 1)
                    $groupNo++
                    $keep = $null; $best = -1
                    foreach ($nm in ($names | Sort-Object)) { $c = if ($refs.ContainsKey($nm)) { $refs[$nm].Count } else { 0 }; if ($c -gt $best) { $best = $c; $keep = $nm } }
                    foreach ($nm in ($names | Sort-Object)) {
                        $r = if ($refs.ContainsKey($nm)) { $refs[$nm] } else { New-Object System.Collections.Generic.List[string] }
                        $objConf.Add([pscustomobject]@{
                                Firewall = $fw; VDOM = $vd; Issue = $issues[$kind]; Type = $kind; Value = $value; Object = $nm
                                RefCount = [double]$r.Count; References = ($r -join ', ')
                                Suggestion = $(if ($nm -eq $keep) { T 'oc.keep' } else { T 'oc.replace' $keep })
                                _Color = $(if ($nm -eq $keep) { '' } else { 'amber' }); _Group = [double]$groupNo
                            })
                    }
                }

                # --- health (once per firewall)
                if ($firstVd) {
                    $firstVd = $false
                    $health.Add([pscustomobject]@{ Firewall = $fw; Item = 'FortiOS'; Value = ("{0} {1} build {2}" -f $r.Model, $r.Version, $r.Build).Trim(); Expires = ''; DaysLeft = $null; Status = (T 'hl.psirt'); _Color = '' })
                    $peers = @($d['hapeer'])
                    if ($peers.Count) {
                        $names = @($peers | ForEach-Object { "$($_.hostname) (prio $($_.priority))" }) -join ', '
                        $health.Add([pscustomobject]@{ Firewall = $fw; Item = 'HA'; Value = (T 'hl.haMembers' @($peers.Count, $names)); Expires = ''; DaysLeft = $null; Status = $(if ($peers.Count -ge 2) { T 'hl.ok' } else { T 'hl.warning' }); _Color = $(if ($peers.Count -ge 2) { '' } else { 'amber' }) })
                    }
                    foreach ($lic in $d['license']) { Add-FNSHealthRows -List $health -Fw $fw -Prefix '' -Obj $lic -Depth 0 -WarnDays $warnDays }
                }
            }

            # --- HOSTS rows
            foreach ($h in $hostMap.Values) {
                $net = $null
                foreach ($x in $ifNets) { if ($x.Start -le $h.IpInt -and $x.End -ge $h.IpInt) { $net = $x; break } }
                $hosts.Add([pscustomobject]@{
                        Firewall = $fw; Network = $(if ($net) { $net.Network } else { '' })
                        Interface = $(if ($h.Interface) { $h.Interface } elseif ($net) { $net.Object } else { '' })
                        IP = $h.IP; MAC = $h.MAC; Hostname = $h.Hostname; Source = ($h.Sources -join ', '); Lease = $h.Lease
                        _Start = [double]$h.IpInt; _End = [double]$h.IpInt
                    })
            }

            # --- SUBNET_USAGE rows (internal interface networks /16 - /30)
            foreach ($x in $ifNets) {
                if ($x.Prefix -lt 16 -or $x.Prefix -gt 30 -or $x.Detail -match '(^|; )WAN(;|$)') { continue }
                [int64]$usable = (Get-BlockSize $x.Prefix) - 2
                $seen = 0; $leases = 0; $resv = 0
                foreach ($h in $hostMap.Values) {
                    if ($h.IpInt -le $x.Start -or $h.IpInt -ge $x.End) { continue }
                    $seen++
                    if ($h.Sources.Contains('DHCP lease')) { $leases++ }
                    if ($h.Sources.Contains('DHCP reserved')) { $resv++ }
                }
                $ranges = New-Object System.Collections.Generic.List[string]; [int64]$rangeSize = 0
                foreach ($srv in $dhcpServers) {
                    if ("$($srv.interface)" -ne $x.Object) { continue }
                    foreach ($rg in $srv.'ip-range') {
                        if (-not $rg -or -not $rg.'start-ip') { continue }
                        $ranges.Add("$($rg.'start-ip')-$($rg.'end-ip')")
                        try { $rangeSize += (ConvertTo-IpInt $rg.'end-ip') - (ConvertTo-IpInt $rg.'start-ip') + 1 } catch { }
                    }
                }
                $pct = if ($usable -gt 0) { [math]::Round(100 * $seen / $usable, 1) } else { 0 }
                $subnets.Add([pscustomobject]@{
                        Firewall = $fw; Interface = $x.Object; Network = $x.Network; Usable = [double]$usable; Seen = [double]$seen; UsedPct = [double]$pct
                        DhcpRange = ($ranges -join ', '); DhcpSize = [double]$rangeSize; Leases = [double]$leases; ReservedIPs = [double]$resv
                        _Start = [double]$x.Start; _End = [double]$x.End; _Color = $(if ($pct -ge 90) { 'red' } elseif ($pct -ge 75) { 'amber' } else { '' })
                    })
            }
        }
        # --- same address name, different value on different firewalls / VDOMs
        foreach ($an in ($nameVals.Keys | Sort-Object)) {
            $vals = $nameVals[$an]
            if ($vals.Count -lt 2 -or @($vals.Values | Sort-Object -Unique).Count -lt 2) { continue }
            $groupNo++
            foreach ($where in ($vals.Keys | Sort-Object)) {
                $parts = $where.Split('|')
                $objConf.Add([pscustomobject]@{
                        Firewall = $parts[0]; VDOM = $parts[1]; Issue = (T 'oc.sameName'); Type = 'address'; Value = $vals[$where]; Object = $an
                        RefCount = $null; References = ''; Suggestion = (T 'oc.align'); _Color = 'red'; _Group = [double]$groupNo
                    })
            }
        }

        foreach ($pair in @(@('Hosts', $hosts.ToArray()), @('Subnets', $subnets.ToArray()), @('Cleanup', $cleanup.ToArray()), @('Health', $health.ToArray()), @('ObjectConflicts', $objConf.ToArray()))) {
            $Inv | Add-Member -NotePropertyName $pair[0] -NotePropertyValue $pair[1] -Force
        }
    }

    # --------------------------------------------------------------------------- history: snapshot and changes between loads
    function Get-FNSSnapshotMap {
        param($Inv)
        $map = @{}
        foreach ($e in $Inv.Entries) { if ($e.Role -in @('Authoritative', 'Transit', 'Reference')) { $map["NET|$($e.Firewall)|$($e.Category) $($e.Object)|$($e.Network)"] = '' } }
        foreach ($v in $Inv.Vpns) { $map["VPN|$($v.Firewall)|$($v.VPN)"] = "peer $($v.Peer); $($v.EffectiveNetworks)" }
        foreach ($p in $Inv.PublicRows) { if ($p.IP) { $map["PUB|$($p.Firewall)|$($p.IP)"] = "$($p.Usage) $($p.Objects)".Trim() } }
        $map
    }

    function Update-FNSChanges {
        <#
        .SYNOPSIS
            Saves the snapshot of this load (derived data, never API responses) in OutputFolder\history and compares it with the previous one.
        #>
        param($Inv, $Cfg)
        $rows = New-Object System.Collections.Generic.List[object]
        $since = ''
        $dir = Join-Path (Get-FNSOutputFolder $Cfg) 'history'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $prev = Get-ChildItem -Path $dir -Filter 'snapshot_*.json' -ErrorAction SilentlyContinue | Sort-Object Name | Select-Object -Last 1
        $cur = Get-FNSSnapshotMap $Inv
        $file = Join-Path $dir ('snapshot_{0:yyyy-MM-dd_HHmmss}.json' -f $Inv.Generated)
        ([pscustomobject]@{ Generated = $Inv.Generated.ToString('yyyy-MM-dd HH:mm'); Items = $cur }) | ConvertTo-Json -Depth 4 -Compress | Set-Content -Path $file -Encoding UTF8
        $keep = [int]$Cfg.HistoryKeep; if ($keep -le 0) { $keep = 50 }
        Get-ChildItem -Path $dir -Filter 'snapshot_*.json' | Sort-Object Name -Descending | Select-Object -Skip $keep | Remove-Item -Force -ErrorAction SilentlyContinue
        if ($prev) {
            $old = Get-Content -Path $prev.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            $since = "$($old.Generated)"
            $oldMap = @{}
            foreach ($prop in $old.Items.PSObject.Properties) { $oldMap[$prop.Name] = "$($prop.Value)" }
            $areas = @{ NET = (T 'chg.net'); VPN = (T 'chg.vpn'); PUB = (T 'chg.pub') }
            $add = {
                param([string]$Key, [string]$Kind, [string]$Before, [string]$After, [string]$Color)
                $parts = $Key.Split('|')
                $obj = ($parts[2..($parts.Count - 1)] -join '  ')
                $rows.Add([pscustomobject]@{ Change = $Kind; Area = $areas[$parts[0]]; Firewall = $parts[1]; Object = $obj; Before = $Before; After = $After; _Color = $Color })
            }
            foreach ($k in ($cur.Keys | Sort-Object)) {
                if (-not $oldMap.ContainsKey($k)) { & $add $k (T 'chg.added') '' $cur[$k] 'green' }
                elseif ($oldMap[$k] -ne $cur[$k]) { & $add $k (T 'chg.changed') $oldMap[$k] $cur[$k] 'amber' }
            }
            foreach ($k in ($oldMap.Keys | Sort-Object)) { if (-not $cur.ContainsKey($k)) { & $add $k (T 'chg.removed') $oldMap[$k] '' 'red' } }
        }
        [pscustomobject]@{ Rows = $rows.ToArray(); Since = $since }
    }

    # --------------------------------------------------------------------------- tables (tabs / export)
    function New-FNSOverviewRow {
        param([string]$Metric, $Names, [hashtable]$Values, $Total, [switch]$Section)
        $h = [ordered]@{ Metric = $Metric }
        foreach ($nm in $Names) { $h[$nm] = $(if ($Section -or $null -eq $Values) { $null } else { $Values[$nm] }) }
        $h['TOTAL'] = $(if ($Section) { $null } else { $Total })
        $h['_Section'] = $(if ($Section) { 'S' } else { '' })
        [pscustomobject]$h
    }

    function Get-FNSOverviewRows {
        param($Inv)
        $names = @($Inv.Firewalls | ForEach-Object { $_.Firewall })
        $rows = New-Object System.Collections.Generic.List[object]
        $count = {
            param([scriptblock]$Filter, $Items)
            $vals = @{}; $tot = 0
            foreach ($nm in $names) { $c = @($Items | Where-Object { $_.Firewall -eq $nm } | Where-Object $Filter).Count; $vals[$nm] = $c; $tot += $c }
            , @($vals, $tot)
        }
        $info = { param([string]$Prop) $vals = @{}; foreach ($f in $Inv.Firewalls) { $vals[$f.Firewall] = "$($f.$Prop)" }; $vals }

        $rows.Add((New-FNSOverviewRow (T 'ov.fw') $names $null $null -Section))
        $rows.Add((New-FNSOverviewRow (T 'ov.host') $names (& $info 'Host') $null))
        $rows.Add((New-FNSOverviewRow (T 'ov.model') $names (& $info 'Model') $null))
        $rows.Add((New-FNSOverviewRow (T 'ov.version') $names (& $info 'Version') $null))
        $rows.Add((New-FNSOverviewRow (T 'ov.hostname') $names (& $info 'Hostname') $null))
        $vals = @{}; foreach ($f in $Inv.Firewalls) { $vals[$f.Firewall] = $f.Collected.ToString('yyyy-MM-dd HH:mm') }
        $rows.Add((New-FNSOverviewRow (T 'ov.collected') $names $vals $null))
        $vals = @{}; $tot = 0; foreach ($f in $Inv.Firewalls) { $vals[$f.Firewall] = $f.Errors; $tot += $f.Errors }
        $rows.Add((New-FNSOverviewRow (T 'ov.errors') $names $vals $tot))

        $rows.Add((New-FNSOverviewRow (T 'ov.net') $names $null $null -Section))
        foreach ($def in @(
                @('ov.interfaces', { $_.Category -eq 'Interface' }),
                @('ov.routes', { $_.Category -eq 'Route' -and $_.Role -eq 'Authoritative' }),
                @('ov.transit', { $_.Role -eq 'Transit' }),
                @('ov.vip', { $_.Category -eq 'VIP' -and $_.Role -eq 'Authoritative' }),
                @('ov.ippool', { $_.Category -eq 'IP Pool' }))) {
            $res = & $count $def[1] $Inv.Entries
            $rows.Add((New-FNSOverviewRow (T $def[0]) $names $res[0] $res[1]))
        }

        $rows.Add((New-FNSOverviewRow (T 'ov.vpn') $names $null $null -Section))
        foreach ($def in @(
                @('ov.vpnCount', { $true }),
                @('ov.vpnEff', { $_.NumEffective -gt 0 }),
                @('ov.vpnNoRoute', { $_.NoRoute }),
                @('ov.vpnNoPolicy', { $_.NoPolicy }))) {
            $res = & $count $def[1] $Inv.Vpns
            $rows.Add((New-FNSOverviewRow (T $def[0]) $names $res[0] $res[1]))
        }
        $vals = @{}; $tot = 0
        foreach ($nm in $names) { $c = 0; foreach ($v in $Inv.Vpns) { if ($v.Firewall -eq $nm) { $c += $v.NumEffective } }; $vals[$nm] = $c; $tot += $c }
        $rows.Add((New-FNSOverviewRow (T 'ov.vpnNets') $names $vals $tot))
        foreach ($def in @(
                @('ov.vpnUp', { $_.State -eq 'up' }),
                @('ov.vpnPartial', { $_.State -eq 'partial' }),
                @('ov.vpnDown', { $_.State -eq 'down' }))) {
            $res = & $count $def[1] $Inv.Vpns
            $rows.Add((New-FNSOverviewRow (T $def[0]) $names $res[0] $res[1]))
        }

        $rows.Add((New-FNSOverviewRow (T 'ov.ipam') $names $null $null -Section))
        foreach ($def in @(
                @('ov.hosts', { $true }, $Inv.Hosts),
                @('ov.subnetsFull', { $_.UsedPct -ge 90 }, $Inv.Subnets),
                @('ov.cleanup', { $true }, $Inv.Cleanup),
                @('ov.objconf', { $true }, $Inv.ObjectConflicts),
                @('ov.licWarn', { $_._Color -in @('red', 'amber') }, $Inv.Health))) {
            $res = & $count $def[1] $def[2]
            $rows.Add((New-FNSOverviewRow (T $def[0]) $names $res[0] $res[1]))
        }
        if ($Inv.ChangesSince) { $rows.Add((New-FNSOverviewRow (T 'ov.changes' $Inv.ChangesSince) $names $null @($Inv.Changes).Count)) }

        $rows.Add((New-FNSOverviewRow (T 'ov.conf') $names $null $null -Section))
        $vals = @{}; $tot = 0
        foreach ($nm in $names) { $c = @($Inv.Conflicts | Where-Object { $_.Severity -eq 'Conflict' -and ($_.FirewallA -eq $nm -or $_.FirewallB -eq $nm) }).Count; $vals[$nm] = $c }
        $tot = @($Inv.Conflicts | Where-Object { $_.Severity -eq 'Conflict' }).Count
        $rows.Add((New-FNSOverviewRow (T 'ov.conflicts') $names $vals $tot))
        $rows.Add((New-FNSOverviewRow (T 'ov.reserved') $names $null $Inv.Reservations))

        $rows.Add((New-FNSOverviewRow (T 'ov.public') $names $null $null -Section))
        foreach ($def in @(
                @('ov.pubTotal', { $_.IP }),
                @('ov.pubUsed', { $_.IP -and $_._Free -ne 'Y' }),
                @('ov.pubFree', { $_._Free -eq 'Y' }))) {
            $res = & $count $def[1] $Inv.PublicRows
            $rows.Add((New-FNSOverviewRow (T $def[0]) $names $res[0] $res[1]))
        }
        $vals = @{}; $tot = 0
        foreach ($nm in $names) { $c = 0; if ($Inv.VipNoPolicy.ContainsKey($nm)) { $c = $Inv.VipNoPolicy[$nm] }; $vals[$nm] = $c; $tot += $c }
        $rows.Add((New-FNSOverviewRow (T 'ov.vipNoPolicy') $names $vals $tot))

        $rows.Add((New-FNSOverviewRow (T 'ov.space') $names $null $null -Section))
        foreach ($p in $Inv.Pools) {
            $size = Get-BlockSize $p.Prefix
            $m = Measure-Usage $p.Start $p.End 256
            $rows.Add((New-FNSOverviewRow (T 'ov.poolUsed' $p.Cidr) $names $null ([math]::Round(100 * $m.Used / $size, 2))))
            [int64]$free24 = 0
            foreach ($g in (Get-FreeGaps $p.Start $p.End)) {
                [int64]$f1 = [math]::Ceiling([double]$g.Start / 256)
                [int64]$f2 = [math]::Floor([double]($g.End + 1) / 256) - 1
                if ($f2 -ge $f1) { $free24 += ($f2 - $f1 + 1) }
            }
            $rows.Add((New-FNSOverviewRow (T 'ov.poolFree24' $p.Cidr) $names $null $free24))
        }
        return , $rows.ToArray()
    }

    function Get-FNSTables {
        <#
        .SYNOPSIS
            Rows of every data tab (English property names; columns starting with _ are hidden and not exported).
        #>
        param($Inv, $Cfg)
        $tables = [ordered]@{}
        $tables[(T 'tab.overview')] = Get-FNSOverviewRows $Inv
        $tables[(T 'tab.changes')] = @($Inv.Changes)
        $tables[(T 'tab.networks')] = @($Inv.Entries | ForEach-Object {
                [pscustomobject]@{ Firewall = $_.Firewall; VDOM = $_.Vdom; Network = $_.Network; Category = $_.Category; Role = $_.Role
                    Object = $_.Object; Detail = $_.Detail; Source = $_.Source; _Start = [double]$_.Start; _End = [double]$_.End }
            })
        $tables[(T 'tab.vpn')] = @($Inv.Vpns | ForEach-Object {
                [pscustomobject]@{ Firewall = $_.Firewall; VDOM = $_.Vdom; VPN = $_.VPN; Peer = $_.Peer; Status = $_.Status; Phase2Up = $_.Phase2Up; TrafficMB = $_.TrafficMB
                    Interface = $_.Interface; Phase2 = $_.Phase2
                    EffectiveNetworks = $_.EffectiveNetworks; Method = $_.Method; Selectors = $_.Selectors; Routes = $_.Routes; Policies = $_.Policies
                    LocalSelectors = $_.LocalSelectors; Notes = $_.Notes; IKE = $_.IKE; Phase1 = $_.Phase1; Phase2Params = $_.Phase2Params; Comment = $_.Comment
                    _Key = "$($_.Firewall)|$($_.Vdom)|$($_.VPN)"; _Color = $_._Color }
            })
        $tables[(T 'tab.public')] = $Inv.PublicRows
        $tables[(T 'tab.subnets')] = @($Inv.Subnets)
        $tables[(T 'tab.hosts')] = @($Inv.Hosts | Sort-Object _Start)
        $tables[(T 'tab.conflicts')] = @($Inv.Conflicts | ForEach-Object {
                [pscustomobject]@{ Severity = $_.Severity; NetworkA = $_.NetworkA; FirewallA = $_.FirewallA; TargetA = $_.TargetA
                    NetworkB = $_.NetworkB; FirewallB = $_.FirewallB; TargetB = $_.TargetB; Note = $_.Note; _Start = [double]$_.Start; _End = [double]$_.End }
            })
        $tables[(T 'tab.objconf')] = @($Inv.ObjectConflicts)
        $tables[(T 'tab.cleanup')] = @($Inv.Cleanup)
        $tables[(T 'tab.health')] = @($Inv.Health)
        $free = New-Object System.Collections.Generic.List[object]
        foreach ($p in $Inv.Pools) {
            foreach ($n in (Get-FreeCidrs $p.Start $p.End)) {
                $free.Add([pscustomobject]@{ Pool = $p.Cidr; FreeNetwork = $n.Cidr; Prefix = $n.Prefix; Addresses = [double](Get-BlockSize $n.Prefix); _Start = [double]$n.Start; _End = [double]$n.End })
            }
        }
        $tables[(T 'tab.free')] = $free.ToArray()
        $tables[(T 'tab.reserved')] = @(Read-FNSReservations $Cfg | ForEach-Object {
                $n = ConvertTo-Net "$($_.Cidr)"
                [pscustomobject]@{ Network = "$($_.Cidr)"; Note = "$($_.Note)"; Created = "$($_.Created)"; By = "$($_.By)"
                    _Start = $(if ($n) { [double]$n.Start } else { [double]0 }); _End = $(if ($n) { [double]$n.End } else { [double]0 }) }
            })
        $tables
    }

    function ConvertTo-FNSDataTable {
        param([object[]]$Rows)
        $dt = New-Object System.Data.DataTable
        if (-not $Rows -or $Rows.Count -eq 0) { return , $dt }
        $props = @($Rows[0].PSObject.Properties.Name)
        foreach ($prop in $props) {
            $type = [string]
            $values = @($Rows | ForEach-Object { $_.$prop } | Where-Object { $null -ne $_ -and "$_" -ne '' })
            if ($values.Count -and -not @($values | Where-Object { -not ($_ -is [int] -or $_ -is [long] -or $_ -is [double] -or $_ -is [decimal]) }).Count) { $type = [double] }
            $hdr = if ($prop.StartsWith('_')) { $prop } else { Get-FNSHeader $prop }
            [void]$dt.Columns.Add($hdr, $type)
        }
        foreach ($item in $Rows) {
            $row = $dt.NewRow()
            for ($i = 0; $i -lt $props.Count; $i++) {
                $value = $item.($props[$i]); $col = $dt.Columns[$i]
                if ($null -eq $value -or ("$value" -eq '' -and $col.DataType -ne [string])) { $row[$i] = [DBNull]::Value }
                elseif ($col.DataType -eq [string]) { $row[$i] = "$value" }
                else { $row[$i] = [double]$value }
            }
            $dt.Rows.Add($row)
        }
        , $dt
    }

    function Get-FNSDataTables {
        param($Tables)
        $out = [ordered]@{}
        foreach ($name in $Tables.Keys) { $out[$name] = ConvertTo-FNSDataTable $Tables[$name] }
        $out
    }

    # --------------------------------------------------------------------------- export
    function ConvertTo-FNSExportRows {
        # localized headers, without the hidden _ columns
        param([object[]]$Rows)
        if (-not $Rows -or -not $Rows.Count) { return @() }
        $sel = foreach ($prop in @($Rows[0].PSObject.Properties.Name)) {
            if ($prop.StartsWith('_')) { continue }
            $header = Get-FNSHeader $prop
            if ($header -eq $prop) { $prop } else { @{ Name = $header; Expression = [scriptblock]::Create("`$_.'$prop'") } }
        }
        @($Rows | Select-Object -Property $sel)
    }

    function Get-FNSSheetName {
        param([string]$Name)
        $sheetName = $Name -replace '[\[\]\*\?/\\:]', '_'
        if ($sheetName.Length -gt 31) { $sheetName = $sheetName.Substring(0, 31) }
        $sheetName
    }

    function Export-FNSCsv {
        param($Tables, [string]$Folder)
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
        foreach ($name in $Tables.Keys) {
            $rows = ConvertTo-FNSExportRows @($Tables[$name])
            if (-not $rows.Count) { continue }
            $rows | Export-Csv -Path (Join-Path $Folder "$(Get-FNSSheetName $name).csv") -NoTypeInformation -Encoding UTF8 -Delimiter ';'
        }
        Write-FNSLog (T 'log.csvSaved' $Folder)
        $Folder
    }

    function Export-FNSExcel {
        <#
        .SYNOPSIS
            One sheet per table. Without the ImportExcel module writes CSV in a folder with the same name. Returns the path.
        #>
        param($Tables, [string]$Path)
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            Write-FNSLog (T 'log.noImportExcel') 'WARN'
            return Export-FNSCsv -Tables $Tables -Folder ([IO.Path]::ChangeExtension($Path, $null).TrimEnd('.'))
        }
        Import-Module ImportExcel -ErrorAction Stop
        if (Test-Path $Path) { Remove-Item $Path -Force }
        $i = 0
        foreach ($name in $Tables.Keys) {
            $rows = ConvertTo-FNSExportRows @($Tables[$name])
            if (-not $rows.Count) { continue }
            $i++
            $excelParams = @{ Path = $Path; WorksheetName = (Get-FNSSheetName $name); TableName = "FNS_$i"; TableStyle = 'Medium2'; AutoSize = $true; BoldTopRow = $true; FreezeTopRow = $true }
            if ($name -eq (T 'tab.conflicts')) { $excelParams.ConditionalText = @(New-ConditionalText -Text 'Conflict' -ConditionalTextColor DarkRed -BackgroundColor MistyRose) }
            $rows | Export-Excel @excelParams
        }
        Write-FNSLog (T 'log.excelSaved' $Path)
        $Path
    }

    # --------------------------------------------------------------------------- collect
    function Invoke-FNSCollect {
        <#
        .SYNOPSIS
            Reads every firewall, keeps the raw data in $script:FNS_Raw and builds the inventory.
        #>
        param($Cfg)
        Initialize-FNSTls $Cfg
        $list = New-Object System.Collections.Generic.List[object]
        foreach ($fw in $Cfg.Firewalls) { $list.Add((Get-FNSFirewallRaw $fw)) }
        $script:FNS_Raw = $list.ToArray()
        Update-FNSInventory $Cfg -Collected
    }

    function Update-FNSInventory {
        <#
        .SYNOPSIS
            Rebuilds inventory and tables from $script:FNS_Raw (after a change to the reservations). Returns @{ Inv; Tables }.
        #>
        param($Cfg, [switch]$Collected)
        $script:FNS_Inv = Build-FNSInventory -RawList $script:FNS_Raw -Reservations (Read-FNSReservations $Cfg) -Cfg $Cfg
        Build-FNSExtras -RawList $script:FNS_Raw -Inv $script:FNS_Inv -Cfg $Cfg
        if ($Collected) {
            try { $script:FNS_Changes = Update-FNSChanges -Inv $script:FNS_Inv -Cfg $Cfg }
            catch { Write-FNSLog (T 'err.generic' $_.Exception.Message) 'WARN'; $script:FNS_Changes = $null }
        }
        $chg = if ($script:FNS_Changes) { $script:FNS_Changes } else { [pscustomobject]@{ Rows = @(); Since = '' } }
        $script:FNS_Inv | Add-Member -NotePropertyName Changes -NotePropertyValue $chg.Rows -Force
        $script:FNS_Inv | Add-Member -NotePropertyName ChangesSince -NotePropertyValue $chg.Since -Force
        $tables = Get-FNSTables -Inv $script:FNS_Inv -Cfg $Cfg
        $script:FNS_Tables = $tables
        $nConf = @($script:FNS_Inv.Conflicts | Where-Object { $_.Severity -eq 'Conflict' }).Count
        Write-FNSLog (T 'log.inventory' @($script:FNS_Inv.Entries.Count, $script:FNS_Inv.Vpns.Count, $nConf))
        [pscustomobject]@{ Inv = $script:FNS_Inv; Tables = $tables }
    }
}

# =====================================================================================
#  HEADLESS MODE (-Auto)
# =====================================================================================
if ($Auto) {
    . $Core
    $ErrorActionPreference = 'Stop'
    $script:FNS_AppDir = $AppDir
    $cfg = Read-FNSConfig $ConfigPath
    $script:FNS_Lang = $cfg.Language
    $out = Get-FNSOutputFolder $cfg
    $logDir = Join-Path $out 'logs'
    New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    $stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
    $script:FNS_LogFile = Join-Path $logDir "fortiNetScope_$stamp.log"
    $exit = 0
    try {
        if (-not @($cfg.Firewalls).Count) { throw (T 'msg.noFirewalls') }
        $result = Invoke-FNSCollect -Cfg $cfg
        $written = Export-FNSExcel -Tables $result.Tables -Path (Join-Path $out "fortiNetScope_$stamp.xlsx")
        if ($written -like '*.xlsx') {
            try { Copy-Item $written (Join-Path $out 'fortiNetScope_LATEST.xlsx') -Force } catch { Write-FNSLog $_.Exception.Message 'WARN' }
        }
        if (@($script:FNS_Raw | Where-Object { $_.Errors.Count }).Count) { $exit = 1 }
        if ([int]$cfg.RetentionDays -gt 0) {
            $cutoff = (Get-Date).AddDays( - [int]$cfg.RetentionDays)
            Get-ChildItem $out -Filter 'fortiNetScope_*.xlsx' | Where-Object { $_.Name -ne 'fortiNetScope_LATEST.xlsx' -and $_.LastWriteTime -lt $cutoff } | Remove-Item -Force
            Get-ChildItem $logDir -Filter '*.log' | Where-Object LastWriteTime -lt $cutoff | Remove-Item -Force
        }
    } catch {
        Write-FNSLog (T 'err.generic' (Format-FNSError $_)) 'ERROR'
        $exit = 1
    }
    exit $exit
}

# =====================================================================================
#  GUI
# =====================================================================================
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    Write-Host 'Start PowerShell with -STA:  powershell.exe -STA -File .\fortiNetScope.ps1' -ForegroundColor Red
    exit 1
}
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. $Core
$script:FNS_AppDir = $AppDir
$cfg = Read-FNSConfig $ConfigPath
$script:FNS_Lang = $cfg.Language

function Convert-FNSXaml([string]$Text) {
    # {{key}} -> localized, XML-escaped string
    [regex]::Replace($Text, '\{\{([\w\.]+)\}\}', [System.Text.RegularExpressions.MatchEvaluator] {
            param($match) [System.Security.SecurityElement]::Escape((T $match.Groups[1].Value))
        })
}

function Import-FNSXaml([string]$Text) {
    [xml]$xml = Convert-FNSXaml $Text
    $win = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xml))
    $map = @{}
    foreach ($node in $xml.SelectNodes("//*[@*[local-name()='Name']]")) {
        $nodeName = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
        if ($nodeName) { $map[$nodeName] = $win.FindName($nodeName) }
    }
    @{ Window = $win; Ui = $map }
}

$script:StylesXaml = @'
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="#1565C0" CornerRadius="3" Padding="18,5">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Background" Value="#0D47A1"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="12,4"/>
      <Setter Property="Margin" Value="6,0,0,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="BorderBrush" Value="#B8C2D0"/>
      <Setter Property="Cursor" Value="Hand"/>
    </Style>
    <Style TargetType="GroupBox">
      <Setter Property="Margin" Value="0,0,10,6"/>
      <Setter Property="Padding" Value="6,4"/>
      <Setter Property="BorderBrush" Value="#C9D2DE"/>
      <Setter Property="Foreground" Value="#0E2A47"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style>
    <Style TargetType="TextBox"><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Height" Value="24"/><Setter Property="FontWeight" Value="Normal"/></Style>
    <Style TargetType="PasswordBox"><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Height" Value="24"/></Style>
    <Style TargetType="ComboBox"><Setter Property="Height" Value="24"/><Setter Property="FontWeight" Value="Normal"/></Style>
    <Style TargetType="CheckBox"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="FontWeight" Value="Normal"/></Style>
'@

$xamlText = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="fortiNetScope" Height="860" Width="1500"
        WindowStartupLocation="CenterScreen" Background="#F3F4F6" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
@@STYLES@@
  </Window.Resources>
  <DockPanel>
    <Border DockPanel.Dock="Top" Background="#FFFFFF" BorderBrush="#DDE3EA" BorderThickness="0,0,0,1">
      <Menu x:Name="mainMenu" Background="Transparent" Padding="4,1">
        <MenuItem Header="{{menu.file}}">
          <MenuItem x:Name="miSettings" Header="{{menu.settings}}"/>
          <Separator/>
          <MenuItem x:Name="miExportXlsx" Header="{{btn.xlsx}}"/>
          <MenuItem x:Name="miExportCsv" Header="{{btn.csvall}}"/>
          <MenuItem x:Name="miExportTab" Header="{{btn.tab}}"/>
          <Separator/>
          <MenuItem x:Name="miFolder" Header="{{btn.folder}}"/>
          <Separator/>
          <MenuItem x:Name="miExit" Header="{{menu.exit}}" InputGestureText="Alt+F4"/>
        </MenuItem>
        <MenuItem Header="{{menu.help}}">
          <MenuItem x:Name="miDocs" Header="{{menu.docs}}" InputGestureText="F1"/>
          <MenuItem x:Name="miUpdates" Header="{{menu.updates}}"/>
          <Separator/>
          <MenuItem x:Name="miAbout" Header="{{menu.about}}"/>
        </MenuItem>
      </Menu>
    </Border>
    <Border DockPanel.Dock="Top" Background="#0E2A47" Padding="16,10">
      <DockPanel>
        <StackPanel Orientation="Horizontal" DockPanel.Dock="Right" VerticalAlignment="Center">
          <TextBlock x:Name="lblGenerated" Foreground="#9FB4D9" Margin="0,0,20,0"/>
          <TextBlock Text="{{lbl.language}}" Foreground="#9FB4D9" Margin="0,0,6,0"/>
          <ComboBox x:Name="cmbLang" Width="100">
            <ComboBoxItem Content="English" Tag="en"/><ComboBoxItem Content="Italiano" Tag="it"/>
          </ComboBox>
        </StackPanel>
        <StackPanel DockPanel.Dock="Left" VerticalAlignment="Center">
          <TextBlock Text="fortiNetScope" Foreground="White" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock Text="{{app.subtitle}}" Foreground="#9FB4D9"/>
        </StackPanel>
        <Border/>
      </DockPanel>
    </Border>

    <Border DockPanel.Dock="Top" Background="White" BorderBrush="#DDE3EA" BorderThickness="0,0,0,1" Padding="12,8,12,2">
      <DockPanel>
        <GroupBox DockPanel.Dock="Right" Header="{{gb.config}}" Margin="0,0,0,6">
          <Button x:Name="btnSettings" Content="{{btn.settings}}" Margin="0"/>
        </GroupBox>
        <WrapPanel x:Name="fwPanel"/>
      </DockPanel>
    </Border>

    <Border DockPanel.Dock="Top" Padding="12,10,12,0">
      <StackPanel x:Name="stepPanel" Orientation="Horizontal" HorizontalAlignment="Center"/>
    </Border>

    <Border DockPanel.Dock="Top" Padding="12,8">
      <DockPanel>
        <StackPanel Orientation="Horizontal">
          <Button x:Name="btnLoad" Content="{{btn.load}}" Margin="0" Style="{StaticResource PrimaryButton}"/>
          <Button x:Name="btnStop" Content="{{btn.stop}}" ToolTip="{{tip.stop}}" IsEnabled="False" Foreground="#B42318" BorderBrush="#E5A3A3"/>
          <Button x:Name="btnXlsx" Content="{{btn.xlsx}}" Margin="16,0,0,0" IsEnabled="False"/>
          <Button x:Name="btnCsvAll" Content="{{btn.csvall}}" IsEnabled="False"/>
          <Button x:Name="btnTab" Content="{{btn.tab}}" IsEnabled="False"/>
          <Button x:Name="btnFolder" Content="{{btn.folder}}"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
          <TextBlock Text="{{lbl.search}}" Margin="0,0,6,0"/>
          <TextBox x:Name="txtFilter" Width="280" ToolTip="{{tip.search}}"/>
          <TextBlock x:Name="lblCount" Margin="10,0,0,0" Foreground="#555" MinWidth="100"/>
        </StackPanel>
      </DockPanel>
    </Border>

    <Border DockPanel.Dock="Bottom" Background="#0E2A47" Padding="10,4">
      <DockPanel>
        <ProgressBar x:Name="prg" Width="180" Height="10" DockPanel.Dock="Right" Foreground="#4FA3F7" Background="#22406E" BorderThickness="0"/>
        <TextBlock DockPanel.Dock="Right" Margin="16,0,16,0" Foreground="#9FB4D9" FontSize="11">
          <Run x:Name="runVersion"/> <Run Text="{{status.by}}"/> <Hyperlink x:Name="lnkAuthor" Foreground="#CFE0F5" TextDecorations="{x:Null}" Cursor="Hand">Thonno</Hyperlink>
        </TextBlock>
        <TextBlock x:Name="lblStatus" Foreground="White" Text="{{st.ready}}" TextTrimming="CharacterEllipsis"/>
      </DockPanel>
    </Border>
    <Expander DockPanel.Dock="Bottom" Header="{{exp.log}}" x:Name="expLog" Margin="8,0,8,4">
      <TextBox x:Name="txtLog" Height="160" IsReadOnly="True" FontFamily="Consolas" FontSize="11" Background="#0E2A47" Foreground="#EEEDF0"
               VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top"/>
    </Expander>

    <Grid Margin="8,0,8,6">
      <TabControl x:Name="tabs" Visibility="Collapsed">
        <TabItem x:Name="tabMap">
          <TabItem.Header><TextBlock Text="{{tab.map}}"/></TabItem.Header>
          <Grid Margin="4">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="460"/>
              <ColumnDefinition Width="6"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <DockPanel Grid.Column="0">
              <TextBlock DockPanel.Dock="Top" Foreground="#5B6B80" Margin="2,2,2,6" TextWrapping="Wrap" Text="{{map.hint}}"/>
              <TreeView x:Name="tvSpace" FontFamily="Consolas" BorderBrush="#C9D2DE"/>
            </DockPanel>
            <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="#E6EAF0"/>
            <Grid Grid.Column="2" Margin="6,0,0,0">
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="2*"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
              </Grid.RowDefinitions>
              <TextBlock x:Name="txtNode" Grid.Row="0" FontWeight="SemiBold" FontSize="14" Foreground="#0E2A47" Margin="0,2,0,6" TextWrapping="Wrap" Text="{{map.select}}"/>
              <TextBlock Grid.Row="1" Text="{{map.inBlock}}" Foreground="#5B6B80" Margin="0,0,0,3"/>
              <ContentControl x:Name="ccNode" Grid.Row="2"/>
              <TextBlock Grid.Row="3" Text="{{map.freeBlocks}}" Foreground="#5B6B80" Margin="0,8,0,3"/>
              <ListBox x:Name="lbNodeFree" Grid.Row="4" FontFamily="Consolas" BorderBrush="#C9D2DE"/>
            </Grid>
          </Grid>
        </TabItem>
        <TabItem x:Name="tabFind">
          <TabItem.Header><TextBlock Text="{{tab.find}}"/></TabItem.Header>
          <Grid Margin="6">
            <Grid.RowDefinitions>
              <RowDefinition Height="*"/>
              <RowDefinition Height="6"/>
              <RowDefinition Height="1.3*"/>
            </Grid.RowDefinitions>
            <Grid Grid.Row="0">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="14"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <DockPanel Grid.Column="0">
                <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,6">
                  <TextBlock Text="{{find.hosts}}" Margin="0,0,6,0"/>
                  <TextBox x:Name="txtHosts" Width="70" ToolTip="{{tip.hosts}}"/>
                  <TextBlock Text="{{find.growth}}" Margin="14,0,6,0"/>
                  <ComboBox x:Name="cmbGrowth" Width="70">
                    <ComboBoxItem Content="0%" Tag="0"/><ComboBoxItem Content="25%" Tag="25"/><ComboBoxItem Content="50%" Tag="50"/><ComboBoxItem Content="100%" Tag="100"/>
                  </ComboBox>
                  <TextBlock x:Name="lblHostsResult" Margin="14,0,0,0" Foreground="#1565C0" FontWeight="SemiBold"/>
                </WrapPanel>
                <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                  <TextBlock Text="{{find.size}}" Margin="0,0,4,0"/>
                  <ComboBox x:Name="cmbPrefix" Width="60" Margin="0,0,14,0"/>
                  <TextBlock Text="{{find.within}}" Margin="0,0,6,0"/>
                  <ComboBox x:Name="cmbWithin" Width="170" IsEditable="True" Margin="0,0,14,0"/>
                  <TextBlock Text="{{find.count}}" Margin="0,0,6,0"/>
                  <TextBox x:Name="txtFindCount" Width="40" Text="10" Margin="0,0,14,0"/>
                  <CheckBox x:Name="chkAvoid" Content="{{find.avoid}}" ToolTip="{{tip.avoid}}" IsChecked="True" Margin="0,0,8,0"/>
                  <Button x:Name="btnFind" Content="{{btn.find}}" Style="{StaticResource PrimaryButton}" Margin="6,0,0,0"/>
                </WrapPanel>
                <GroupBox DockPanel.Dock="Bottom" Header="{{find.reserveHdr}}" Margin="0,8,0,0">
                  <StackPanel Orientation="Horizontal">
                    <TextBox x:Name="txtResCidr" Width="160" FontFamily="Consolas"/>
                    <TextBox x:Name="txtResNote" Width="320" Margin="6,0,0,0" ToolTip="{{tip.resNote}}"/>
                    <Button x:Name="btnReserve" Content="{{btn.reserve}}"/>
                    <Button x:Name="btnToPlan" Content="{{btn.toPlan}}" ToolTip="{{tip.toPlan}}"/>
                  </StackPanel>
                </GroupBox>
                <ListBox x:Name="lbFound" FontFamily="Consolas" DisplayMemberPath="Label" BorderBrush="#C9D2DE"/>
              </DockPanel>
              <DockPanel Grid.Column="2">
                <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                  <Button x:Name="btnResDelete" Content="{{btn.resDelete}}" DockPanel.Dock="Right"/>
                  <TextBlock Text="{{res.title}}" FontWeight="SemiBold" Foreground="#0E2A47"/>
                </DockPanel>
                <ContentControl x:Name="ccRes"/>
              </DockPanel>
            </Grid>
            <GridSplitter Grid.Row="1" HorizontalAlignment="Stretch" Background="#E6EAF0"/>
            <GroupBox Grid.Row="2" Header="{{plan.title}}" Margin="0,4,0,0">
              <DockPanel>
                <WrapPanel DockPanel.Dock="Top" Margin="0,2,0,6">
                  <TextBlock Text="{{plan.base}}" Margin="0,0,6,0" FontWeight="Normal"/>
                  <TextBox x:Name="txtPlanBase" Width="160" FontFamily="Consolas"/>
                  <Button x:Name="btnPlanLoad" Content="{{btn.planLoad}}"/>
                  <Button x:Name="btnPlanReset" Content="{{btn.planReset}}"/>
                  <Button x:Name="btnPlanReserve" Content="{{btn.planReserve}}" Margin="16,0,0,0"/>
                  <Button x:Name="btnPlanExport" Content="{{btn.planExport}}" ToolTip="{{tip.planExport}}"/>
                  <TextBlock x:Name="lblPlanInfo" Margin="14,0,0,0" Foreground="#5B6B80" FontWeight="Normal"/>
                </WrapPanel>
                <DataGrid x:Name="dgPlan" AutoGenerateColumns="False" IsReadOnly="False" CanUserAddRows="False" CanUserDeleteRows="False" CanUserSortColumns="False"
                          HeadersVisibility="Column" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#E6EAF0" BorderBrush="#C9D2DE"
                          SelectionMode="Single" SelectionUnit="FullRow" FontWeight="Normal">
                  <DataGrid.RowStyle>
                    <Style TargetType="DataGridRow">
                      <Style.Triggers>
                        <DataTrigger Binding="{Binding Color}" Value="red"><Setter Property="Background" Value="#FDE2E2"/></DataTrigger>
                        <DataTrigger Binding="{Binding Color}" Value="amber"><Setter Property="Background" Value="#FFF4D6"/></DataTrigger>
                        <DataTrigger Binding="{Binding Color}" Value="green"><Setter Property="Background" Value="#E6F6EA"/></DataTrigger>
                      </Style.Triggers>
                    </Style>
                  </DataGrid.RowStyle>
                  <DataGrid.Columns>
                    <DataGridTextColumn Header="{{plan.subnet}}" Binding="{Binding Subnet}" FontFamily="Consolas" FontWeight="SemiBold" IsReadOnly="True"/>
                    <DataGridTextColumn Header="{{plan.netmask}}" Binding="{Binding Netmask}" FontFamily="Consolas" IsReadOnly="True"/>
                    <DataGridTextColumn Header="{{plan.range}}" Binding="{Binding Range}" FontFamily="Consolas" IsReadOnly="True"/>
                    <DataGridTextColumn Header="{{plan.usable}}" Binding="{Binding Usable}" IsReadOnly="True"/>
                    <DataGridTemplateColumn Header="" IsReadOnly="True">
                      <DataGridTemplateColumn.CellTemplate>
                        <DataTemplate>
                          <StackPanel Orientation="Horizontal">
                            <Button Content="{{btn.divide}}" Tag="{Binding Key}" Uid="divide" IsEnabled="{Binding CanDivide}" Padding="8,0" Margin="2,1,4,1"/>
                            <Button Content="{{btn.join}}" Tag="{Binding Key}" Uid="join" IsEnabled="{Binding CanJoin}" Padding="8,0" Margin="0,1,2,1"/>
                          </StackPanel>
                        </DataTemplate>
                      </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>
                    <DataGridTextColumn Header="{{plan.note}}" Binding="{Binding Note, Mode=TwoWay, UpdateSourceTrigger=LostFocus}" Width="*" MinWidth="160"/>
                    <DataGridTextColumn Header="{{plan.status}}" Binding="{Binding Status}" Width="1.3*" IsReadOnly="True"/>
                  </DataGrid.Columns>
                </DataGrid>
              </DockPanel>
            </GroupBox>
          </Grid>
        </TabItem>
      </TabControl>
      <TextBlock x:Name="lblEmpty" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="#8A94A6" FontSize="14" TextAlignment="Center"
                 Text="{{empty.ready}}"/>
    </Grid>
  </DockPanel>
</Window>
'@

$loaded = Import-FNSXaml ($xamlText.Replace('@@STYLES@@', $script:StylesXaml))
$Window = $loaded.Window
$ui = $loaded.Ui
$Window.Title = "fortiNetScope $FNS_Version"
$Brush = New-Object System.Windows.Media.BrushConverter

function Show-Msg([string]$Text, [string]$Title, [string]$Buttons = 'OK', [string]$Icon = 'Information') {
    [System.Windows.MessageBox]::Show($Window, $Text, $Title, $Buttons, $Icon)
}

# ---------------------------------------------------------------- firewall boxes, LEDs, step chips
$script:FwUi = @{}
$script:StepState = @{}
$script:StepUi = @{}

function Set-Led([string]$FwName, [string]$State, [string]$Text) {
    $box = $script:FwUi[$FwName]; if (-not $box) { return }
    $color = switch ($State) { 'ok' { '#2EA043' } 'err' { '#D1242F' } 'busy' { '#E3A008' } 'warn' { '#E3A008' } default { '#B0B0B0' } }
    $box.Led.Fill = $Brush.ConvertFromString($color)
    if ($null -ne $Text) { $box.Label.Text = $Text; $box.Label.ToolTip = $Text }
    Set-Step "fw:$FwName" $(switch ($State) { 'ok' { 'done' } 'warn' { 'done' } 'err' { 'error' } 'busy' { 'busy' } default { 'todo' } })
}

function New-StepChip([string]$Key, [int]$Num, [string]$Label) {
    $chip = New-Object System.Windows.Controls.Border
    $chip.CornerRadius = New-Object System.Windows.CornerRadius 15
    $chip.Padding = New-Object System.Windows.Thickness 6, 4, 14, 4
    $chip.BorderThickness = New-Object System.Windows.Thickness 1
    $content = New-Object System.Windows.Controls.StackPanel
    $content.Orientation = 'Horizontal'
    $circle = New-Object System.Windows.Controls.Border
    $circle.Width = 22; $circle.Height = 22
    $circle.CornerRadius = New-Object System.Windows.CornerRadius 11
    $circle.Margin = New-Object System.Windows.Thickness 0, 0, 8, 0
    $glyph = New-Object System.Windows.Controls.TextBlock
    $glyph.HorizontalAlignment = 'Center'; $glyph.VerticalAlignment = 'Center'; $glyph.FontWeight = 'Bold'; $glyph.FontSize = 12
    $glyph.Foreground = $Brush.ConvertFromString('#FFFFFF')
    $circle.Child = $glyph
    $caption = New-Object System.Windows.Controls.TextBlock
    $caption.Text = $Label; $caption.VerticalAlignment = 'Center'; $caption.FontWeight = 'SemiBold'
    [void]$content.Children.Add($circle); [void]$content.Children.Add($caption)
    $chip.Child = $content
    $script:StepUi[$Key] = @{ Border = $chip; Circle = $circle; Glyph = $glyph; Text = $caption; Num = $Num }
    $chip
}

function Set-Step([string]$Key, [string]$State) {
    $script:StepState[$Key] = $State
    $chipUi = $script:StepUi[$Key]; if (-not $chipUi) { return }
    $colors = switch ($State) {
        'done' { @('#E6F6EA', '#9AD9AE', '#2EA043', [string][char]0x2713, '#1E6B34') }
        'busy' { @('#FFF6DD', '#F0CF7A', '#E3A008', [string][char]0x2026, '#7A5200') }
        'error' { @('#FDECEC', '#F2A9A5', '#D1242F', [string][char]0x2715, '#9F1D1D') }
        default { @('#FFFFFF', '#D3DAE3', '#9AA6B6', "$($chipUi.Num)", '#5B6B80') }
    }
    $chipUi.Border.Background = $Brush.ConvertFromString($colors[0])
    $chipUi.Border.BorderBrush = $Brush.ConvertFromString($colors[1])
    $chipUi.Circle.Background = $Brush.ConvertFromString($colors[2])
    $chipUi.Glyph.Text = $colors[3]
    $chipUi.Text.Foreground = $Brush.ConvertFromString($colors[4])
}

function Update-Steps {
    $ui.stepPanel.Children.Clear()
    $script:StepUi = @{}
    $steps = New-Object System.Collections.Generic.List[object]
    foreach ($fw in $cfg.Firewalls) { $steps.Add(@("fw:$($fw.Name)", (T 'step.test' $fw.Name))) }
    $steps.Add(@('load', (T 'btn.load')))
    $i = 0
    foreach ($stepDef in $steps) {
        $i++
        if ($i -gt 1) {
            $sep = New-Object System.Windows.Controls.TextBlock
            $sep.Text = [string][char]0x203A; $sep.FontSize = 20; $sep.VerticalAlignment = 'Center'
            $sep.Margin = New-Object System.Windows.Thickness 10, -3, 10, 0
            $sep.Foreground = $Brush.ConvertFromString('#9AA6B6')
            [void]$ui.stepPanel.Children.Add($sep)
        }
        [void]$ui.stepPanel.Children.Add((New-StepChip $stepDef[0] $i $stepDef[1]))
        $state = if ($script:StepState.ContainsKey($stepDef[0])) { $script:StepState[$stepDef[0]] } else { 'todo' }
        Set-Step $stepDef[0] $state
    }
}

function Update-FirewallPanel {
    $ui.fwPanel.Children.Clear()
    $script:FwUi = @{}
    foreach ($fw in $cfg.Firewalls) {
        $gb = New-Object System.Windows.Controls.GroupBox
        $gb.Header = $fw.Name
        $sp = New-Object System.Windows.Controls.StackPanel
        $sp.Orientation = 'Horizontal'
        $hostText = New-Object System.Windows.Controls.TextBlock
        $hostText.Text = "$($fw.Host):$($fw.Port)"; $hostText.FontWeight = 'Normal'; $hostText.FontFamily = 'Consolas'; $hostText.Margin = New-Object System.Windows.Thickness 0, 0, 4, 0
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = T 'btn.test'; $btn.Tag = $fw.Name
        $btn.Add_Click({ param($source, $evtArgs) Start-FNSTest "$($source.Tag)" })
        $led = New-Object System.Windows.Shapes.Ellipse
        $led.Width = 12; $led.Height = 12; $led.Fill = $Brush.ConvertFromString('#B0B0B0'); $led.Margin = New-Object System.Windows.Thickness 8, 0, 4, 0
        $lbl = New-Object System.Windows.Controls.TextBlock
        $lbl.Foreground = $Brush.ConvertFromString('#666666'); $lbl.FontWeight = 'Normal'; $lbl.MinWidth = 140; $lbl.MaxWidth = 320; $lbl.TextTrimming = 'CharacterEllipsis'
        $lbl.Text = if ($fw.TokenEnc) { T 'st.nottested' } else { T 'st.notoken' }
        foreach ($c in @($hostText, $btn, $led, $lbl)) { [void]$sp.Children.Add($c) }
        $gb.Content = $sp
        [void]$ui.fwPanel.Children.Add($gb)
        $script:FwUi[$fw.Name] = @{ Led = $led; Label = $lbl; Button = $btn }
    }
    Update-Steps
}

# ---------------------------------------------------------------- background runspace (persistent)
$FNS_Sync = [hashtable]::Synchronized(@{ Log = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]' })
$script:FNS_Sync = $FNS_Sync
$script:RS = [runspacefactory]::CreateRunspace()
$script:RS.ApartmentState = 'STA'
$script:RS.ThreadOptions = 'ReuseThread'
$script:RS.Open()
$script:RS.SessionStateProxy.SetVariable('FNS_Sync', $FNS_Sync)
$script:RS.SessionStateProxy.SetVariable('FNS_AppDir', $AppDir)
$script:RS.SessionStateProxy.SetVariable('FNS_Lang', $cfg.Language)
$CoreText = $Core.ToString()
$script:Job = $null
$script:HasData = $false

function Set-Busy([bool]$Busy, [string]$Text) {
    foreach ($control in 'btnLoad', 'btnSettings', 'miSettings', 'miUpdates', 'btnFind', 'btnReserve', 'btnResDelete', 'cmbLang') { $ui[$control].IsEnabled = -not $Busy }
    foreach ($box in $script:FwUi.Values) { $box.Button.IsEnabled = -not $Busy }
    $ui.btnStop.IsEnabled = $Busy
    foreach ($control in 'btnXlsx', 'btnCsvAll', 'btnTab', 'miExportXlsx', 'miExportCsv', 'miExportTab') { $ui[$control].IsEnabled = (-not $Busy) -and $script:HasData }
    $ui.prg.IsIndeterminate = $Busy
    if ($Text) { $ui.lblStatus.Text = $Text }
    $Window.Cursor = if ($Busy) { [System.Windows.Input.Cursors]::AppStarting } else { $null }
}

function Start-FNSJob {
    param([string]$Title, [string]$Script, [hashtable]$Vars = @{}, [scriptblock]$OnDone, [string]$Step)
    if ($script:Job) { return }
    $script:RS.SessionStateProxy.SetVariable('Cfg', $cfg)
    foreach ($varName in $Vars.Keys) { $script:RS.SessionStateProxy.SetVariable($varName, $Vars[$varName]) }
    $ps = [powershell]::Create()
    $ps.Runspace = $script:RS
    $prefix = "`$ErrorActionPreference = 'Stop'`n`$script:FNS_Sync = `$FNS_Sync`n`$script:FNS_AppDir = `$FNS_AppDir`n`$script:FNS_Lang = `$FNS_Lang`n"
    [void]$ps.AddScript($prefix + "try {`n" + $Script + "`n} catch { if (Get-Command Format-FNSError -ErrorAction SilentlyContinue) { Write-FNSLog (Format-FNSError `$_) 'ERROR' }; throw }")
    $script:Job = @{ PS = $ps; Handle = $ps.BeginInvoke(); OnDone = $OnDone; Step = $Step; Cancelled = $false }
    if ($Step) { Set-Step $Step 'busy' }
    Set-Busy $true $Title
}

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(200)
$timer.Add_Tick({
        $line = $null; $got = $false
        while ($FNS_Sync.Log.TryDequeue([ref]$line)) { $ui.txtLog.AppendText($line + "`r`n"); $ui.lblStatus.Text = $line; $got = $true }
        if ($got) { $ui.txtLog.ScrollToEnd() }
        if ($script:Job -and $script:Job.Handle.IsCompleted) {
            $finishedJob = $script:Job; $script:Job = $null
            $out = $null; $err = $null
            try { $out = $finishedJob.PS.EndInvoke($finishedJob.Handle) }
            catch { $err = if ($_.Exception.InnerException) { $_.Exception.InnerException } else { $_.Exception } }
            $finishedJob.PS.Dispose()
            Set-Busy $false $null
            if ($finishedJob.Cancelled) {
                $ui.txtLog.AppendText((T 'st.cancelled') + "`r`n"); $ui.lblStatus.Text = T 'st.cancelled'
                if ($finishedJob.Step) { Set-Step $finishedJob.Step 'todo' }
                return
            }
            if ($err) { $ui.txtLog.AppendText((T 'err.generic' $err.Message) + "`r`n"); $ui.lblStatus.Text = (T 'err.generic' $err.Message); $ui.txtLog.ScrollToEnd() }
            if ($finishedJob.OnDone) {
                try { & $finishedJob.OnDone $out $err }
                catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
            }
        }
    })
$timer.Start()

# first job: load the engine into the runspace
Start-FNSJob -Title (T 'job.init') -Script ($CoreText + "`nWrite-FNSLog (T 'log.ready' '$FNS_Version')") -OnDone {
    param($out, $err)
    Start-FNSStartupUpdateCheck
}

# ---------------------------------------------------------------- grids and data tabs
function New-FNSGrid {
    param([System.Data.DataTable]$Table, [switch]$Overview, [switch]$Conflicts)
    $grid = New-Object System.Windows.Controls.DataGrid
    $grid.IsReadOnly = $true
    $grid.AutoGenerateColumns = $true
    $grid.CanUserAddRows = $false
    $grid.HeadersVisibility = 'Column'
    $grid.GridLinesVisibility = 'Horizontal'
    $grid.HorizontalGridLinesBrush = $Brush.ConvertFromString('#E6EAF0')
    $grid.AlternatingRowBackground = $Brush.ConvertFromString('#F5F8FC')
    $grid.BorderBrush = $Brush.ConvertFromString('#C9D2DE')
    $grid.SelectionUnit = 'CellOrRowHeader'
    $grid.ClipboardCopyMode = 'IncludeHeader'
    $grid.Add_AutoGeneratingColumn({
            param($source, $evtArgs)
            $name = $evtArgs.PropertyName
            if ($name.StartsWith('_')) { $evtArgs.Cancel = $true; return }
            $evtArgs.Column.Header = $name
            $colFilters = $source.ItemsSource.Table.ExtendedProperties['fnsColFilter']
            $evtArgs.Column.HeaderTemplate = Get-FNSHeaderTemplate -Active:($colFilters -and $colFilters.ContainsKey($name))
            $tbl = $source.ItemsSource.Table
            if ($tbl.Columns.Contains('_Start') -and $name -in @((Get-FNSHeader 'Network'), (Get-FNSHeader 'NetworkA'), (Get-FNSHeader 'FreeNetwork'), 'IP')) {
                $evtArgs.Column.SortMemberPath = '_Start'
            }
            if ($evtArgs.PropertyType -eq [double]) {
                $evtArgs.Column.Binding.StringFormat = '#,##0.##'
                $alignStyle = New-Object System.Windows.Style ([System.Windows.Controls.TextBlock])
                $alignStyle.Setters.Add((New-Object System.Windows.Setter ([System.Windows.Controls.TextBlock]::TextAlignmentProperty), ([System.Windows.TextAlignment]::Right)))
                $evtArgs.Column.ElementStyle = $alignStyle
            }
        })
    # click on the ▾: no sort (the header sorts on mouse up), the filter opens on mouse up
    $grid.Add_PreviewMouseLeftButtonDown({
            param($source, $evtArgs)
            $glyph = $evtArgs.OriginalSource
            if ($glyph -is [System.Windows.Controls.TextBlock] -and "$($glyph.Tag)" -eq 'fnsflt') { $evtArgs.Handled = $true }
        })
    $grid.Add_PreviewMouseLeftButtonUp({
            param($source, $evtArgs)
            $glyph = $evtArgs.OriginalSource
            if ($glyph -is [System.Windows.Controls.TextBlock] -and "$($glyph.Tag)" -eq 'fnsflt') {
                $evtArgs.Handled = $true
                $header = $glyph
                while ($header -and -not ($header -is [System.Windows.Controls.Primitives.DataGridColumnHeader])) { $header = [System.Windows.Media.VisualTreeHelper]::GetParent($header) }
                if ($header -and $header.Column) {
                    try { Show-FNSColumnFilter $source $header.Column $glyph } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
                }
            }
        })
    if ($Overview) {
        $grid.CanUserSortColumns = $false
        $grid.Add_LoadingRow({
                param($source, $evtArgs)
                $row = $evtArgs.Row.Item
                if ($row -and "$($row['_Section'])" -eq 'S') { $evtArgs.Row.FontWeight = 'Bold'; $evtArgs.Row.Background = $Brush.ConvertFromString('#DCE6F2') }
                else { $evtArgs.Row.FontWeight = 'Normal'; $evtArgs.Row.ClearValue([System.Windows.Controls.Control]::BackgroundProperty) }
            })
    }
    if ($Table.Columns.Contains('_Color')) {
        $grid.Add_LoadingRow({
                param($source, $evtArgs)
                $row = $evtArgs.Row.Item
                $color = if ($row) { "$($row['_Color'])" } else { '' }
                switch ($color) {
                    'red' { $evtArgs.Row.Background = $Brush.ConvertFromString('#FDE2E2') }
                    'amber' { $evtArgs.Row.Background = $Brush.ConvertFromString('#FFF4D6') }
                    'green' { $evtArgs.Row.Background = $Brush.ConvertFromString('#E6F6EA') }
                    default { $evtArgs.Row.ClearValue([System.Windows.Controls.Control]::BackgroundProperty) }
                }
            })
    }
    if ($Conflicts) {
        $grid.Add_LoadingRow({
                param($source, $evtArgs)
                $row = $evtArgs.Row.Item
                if ($row -and "$($row[(Get-FNSHeader 'Severity')])" -eq 'Conflict') { $evtArgs.Row.Background = $Brush.ConvertFromString('#FDE2E2') }
                else { $evtArgs.Row.ClearValue([System.Windows.Controls.Control]::BackgroundProperty) }
            })
    }
    $grid.Add_MouseDoubleClick({
            param($source, $evtArgs)
            $item = $null
            try { $item = $evtArgs.OriginalSource.DataContext } catch { }
            if ($item -is [System.Data.DataRowView]) { Show-FNSRowDetail $item }
        })
    $grid.ItemsSource = $Table.DefaultView
    $grid
}

function Show-FNSRowDetail($RowView) {
    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="{{title.detail}}" Width="760" Height="520" WindowStartupLocation="CenterOwner" Background="#F3F4F6" FontFamily="Segoe UI" FontSize="12">
  <DockPanel Margin="10">
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
      <Button x:Name="btnCopy" Content="{{btn.copy}}" Padding="14,4" Margin="0,0,6,0"/>
      <Button x:Name="btnClose" Content="{{btn.close}}" Padding="14,4" IsCancel="True"/>
    </StackPanel>
    <DataGrid x:Name="dg" AutoGenerateColumns="False" IsReadOnly="True" HeadersVisibility="None" GridLinesVisibility="Horizontal"
              HorizontalGridLinesBrush="#E6EAF0" BorderBrush="#C9D2DE" CanUserAddRows="False">
      <DataGrid.Columns>
        <DataGridTextColumn Binding="{Binding Field}" FontWeight="SemiBold" Width="170"/>
        <DataGridTextColumn Binding="{Binding Value}" Width="*">
          <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></DataGridTextColumn.ElementStyle>
        </DataGridTextColumn>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>
</Window>
'@
    $d = Import-FNSXaml $xaml
    $d.Window.Owner = $Window
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($col in $RowView.Row.Table.Columns) {
        if ($col.ColumnName.StartsWith('_')) { continue }
        $value = "$($RowView[$col.ColumnName])"
        if ($value.Contains(', ')) { $value = $value.Replace(', ', "`n") }
        $pairs.Add([pscustomobject]@{ Field = $col.ColumnName; Value = $value })
    }
    $d.Ui.dg.ItemsSource = $pairs.ToArray()
    $d.Ui.btnClose.Add_Click({ param($source, $evtArgs) $source.Tag.Close() })
    $d.Ui.btnClose.Tag = $d.Window
    $d.Ui.btnCopy.Tag = $pairs
    $d.Ui.btnCopy.Add_Click({ param($source, $evtArgs) [System.Windows.Clipboard]::SetText((($source.Tag | ForEach-Object { "$($_.Field)`t$($_.Value -replace "`n", ', ')" }) -join "`r`n")) })
    [void]$d.Window.ShowDialog()
}

function Get-FNSTextFilterExpr([System.Data.DataTable]$Table, [string]$Text) {
    # search box: an IP / CIDR filters by range (_Start/_End, or the VPNs that reach it); any other text = LIKE on every column
    if (-not $Text) { return '' }
    $q = ConvertTo-Net $Text
    if ($q -and $Table.Columns.Contains('_Start')) { return "[_Start] <= $($q.End) AND [_End] >= $($q.Start)" }
    if ($q -and $Table.Columns.Contains('_Key') -and $script:FNS_Inv) {
        $keys = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($e in $script:FNS_Inv.Entries) {
            if ($e.Category -like 'VPN-*' -and $e.Start -le $q.End -and $q.Start -le $e.End) { [void]$keys.Add(("{0}|{1}|{2}" -f $e.Firewall, $e.Vdom, $e.Object).Replace("'", "''")) }
        }
        if ($keys.Count) { return "[_Key] IN ('" + (($keys | ForEach-Object { $_ }) -join "','") + "')" }
        return "[_Key] = '-'"
    }
    $pattern = $Text.Replace("'", "''")
    $pattern = [regex]::Replace($pattern, '[\[\]\*%]', [System.Text.RegularExpressions.MatchEvaluator] { param($match) "[$($match.Value)]" })
    $parts = foreach ($column in $Table.Columns) {
        if ($column.ColumnName.StartsWith('_')) { continue }
        "CONVERT([$($column.ColumnName.Replace(']','\]'))], 'System.String') LIKE '%$pattern%'"
    }
    ($parts -join ' OR ')
}

function Get-FNSColFilterExpr([System.Data.DataTable]$Table, [string]$Skip) {
    # column filters (header ▾) of a table as DataView expressions, except the column Skip
    $filters = $Table.ExtendedProperties['fnsColFilter']
    if (-not $filters) { return @() }
    @(foreach ($colName in @($filters.Keys)) { if ($colName -ne $Skip -and $Table.Columns.Contains($colName)) { "($($filters[$colName].Expr))" } })
}

function Set-FNSRowFilter([System.Data.DataTable]$Table, [string]$Text) {
    # DataView filter: search box AND column filters
    $dv = $Table.DefaultView
    $Text = "$Text".Trim()
    $Table.ExtendedProperties['fnsText'] = $Text
    $all = New-Object System.Collections.Generic.List[string]
    $textExpr = Get-FNSTextFilterExpr $Table $Text
    if ($textExpr) { $all.Add("($textExpr)") }
    foreach ($e in (Get-FNSColFilterExpr $Table '')) { $all.Add($e) }
    try { $dv.RowFilter = ($all.ToArray() -join ' AND ') } catch { try { $dv.RowFilter = '' } catch { } }
}

function Get-FNSHeaderTemplate([switch]$Active) {
    # column header: name + ▾ that opens the column filter (blue ▼ when the filter is on)
    $key = if ($Active) { 'On' } else { 'Off' }
    if (-not $script:FNS_HeaderTemplates) { $script:FNS_HeaderTemplates = @{} }
    if (-not $script:FNS_HeaderTemplates[$key]) {
        $glyph = if ($Active) { 'Text="&#x25BC;" Foreground="#1A73E8" FontWeight="Bold"' } else { 'Text="&#x25BE;" Foreground="#8A97A8"' }
        $tip = [System.Security.SecurityElement]::Escape((T 'flt.tip'))
        $script:FNS_HeaderTemplates[$key] = [System.Windows.Markup.XamlReader]::Parse(@"
<DataTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"><DockPanel><TextBlock Tag="fnsflt" $glyph DockPanel.Dock="Right" Margin="6,0,0,0" Padding="2,0" Cursor="Hand" Background="Transparent" ToolTip="$tip"/><TextBlock Text="{Binding}"/></DockPanel></DataTemplate>
"@)
    }
    $script:FNS_HeaderTemplates[$key]
}

function Show-FNSColumnFilter($Grid, $Column, $Anchor) {
    <#
        Excel-like filter of one column (as in HybridScope): the values of the rows that pass the other filters, with checkboxes.
        Saved in the DataTable (ExtendedProperties fnsColFilter) and applied by Set-FNSRowFilter.
    #>
    $dt = $Grid.ItemsSource.Table
    $colName = "$($Column.Header)"
    if (-not $dt -or -not $dt.Columns.Contains($colName)) { return }
    $dc = $dt.Columns[$colName]
    $filters = $dt.ExtendedProperties['fnsColFilter']
    if (-not $filters) { $filters = @{}; $dt.ExtendedProperties['fnsColFilter'] = $filters }
    $current = $filters[$colName]
    $isNum = $dc.DataType -eq [double]
    $inv = [System.Globalization.CultureInfo]::InvariantCulture

    # values of the rows visible with the other filters (and the search box)
    $view = New-Object System.Data.DataView $dt
    $others = New-Object System.Collections.Generic.List[string]
    $textExpr = Get-FNSTextFilterExpr $dt "$($dt.ExtendedProperties['fnsText'])"
    if ($textExpr) { $others.Add("($textExpr)") }
    foreach ($e in (Get-FNSColFilterExpr $dt $colName)) { $others.Add($e) }
    try { $view.RowFilter = ($others.ToArray() -join ' AND ') } catch { }
    $values = @{}
    foreach ($drv in $view) {
        $value = $drv.Row[$dc]
        if ($value -is [DBNull] -or "$value" -eq '') { $k = ''; $sortKey = $null }
        elseif ($isNum) { $k = ([double]$value).ToString('R', $inv); $sortKey = [double]$value }
        else { $k = "$value"; $sortKey = "$value" }
        if (-not $values.ContainsKey($k)) { $values[$k] = [pscustomobject]@{ Key = $k; Sort = $sortKey; Label = $(if ($k -eq '') { T 'flt.blank' } elseif ($isNum) { ([double]$value).ToString('#,##0.##') } else { $k }) } }
    }
    $items = @($values.Values | Where-Object { $_.Key -ne '' } | Sort-Object Sort) + @($values.Values | Where-Object { $_.Key -eq '' })

    $xaml = @"
<Border xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Background="White" BorderBrush="#B8C2D0" BorderThickness="1" Padding="8" Width="300">
  <Border.Effect><DropShadowEffect BlurRadius="8" ShadowDepth="2" Opacity="0.25"/></Border.Effect>
  <DockPanel>
    <TextBlock DockPanel.Dock="Top" Text="$([System.Security.SecurityElement]::Escape($colName))" FontWeight="SemiBold" Margin="0,0,0,6"/>
    <TextBox Name="txtSearch" DockPanel.Dock="Top" Margin="0,0,0,6" Padding="3,2" ToolTip="$([System.Security.SecurityElement]::Escape((T 'flt.search')))"/>
    <CheckBox Name="chkAll" DockPanel.Dock="Top" Content="$([System.Security.SecurityElement]::Escape((T 'flt.all')))" Margin="3,0,0,4" FontWeight="SemiBold" IsThreeState="False"/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
      <Button Name="btnClear" Content="$([System.Security.SecurityElement]::Escape((T 'flt.clear')))" Padding="10,3" Margin="0,0,6,0" Background="White" BorderBrush="#B8C2D0"/>
      <Button Name="btnOk" Content="OK" Padding="18,3" Background="#1A4A7A" Foreground="White" BorderBrush="#1A4A7A"/>
    </StackPanel>
    <ListBox Name="lstValues" MaxHeight="330" MinHeight="60" BorderBrush="#E0E4EA"/>
  </DockPanel>
</Border>
"@
    $border = [System.Windows.Markup.XamlReader]::Parse($xaml)
    $popup = New-Object System.Windows.Controls.Primitives.Popup
    $popup.Child = $border
    $popup.PlacementTarget = $Anchor
    $popup.Placement = 'Bottom'
    $popup.StaysOpen = $false
    $popup.AllowsTransparency = $true
    $state = @{ Popup = $popup; Table = $dt; Column = $Column; ColName = $colName; DataType = $dc.DataType; Boxes = (New-Object System.Collections.Generic.List[object])
        List = $border.FindName('lstValues'); All = $border.FindName('chkAll'); Search = $border.FindName('txtSearch') }
    foreach ($item in $items) {
        $box = New-Object System.Windows.Controls.CheckBox
        $box.Content = $item.Label; $box.Tag = $item.Key; $box.Margin = '2,1'
        $box.IsChecked = if ($current) { $current.Chosen.Contains($item.Key) } else { $true }
        $state.Boxes.Add($box); [void]$state.List.Items.Add($box)
    }
    $unchecked = 0; foreach ($box in $state.Boxes) { if (-not $box.IsChecked) { $unchecked++ } }
    $state.All.IsChecked = ($unchecked -eq 0)
    $border.Tag = $state

    $state.All.Tag = $state
    $state.All.Add_Click({
            param($source, $evtArgs)
            $st = $source.Tag
            foreach ($box in $st.Boxes) { if ($box.Visibility -eq 'Visible') { $box.IsChecked = [bool]$source.IsChecked } }
        })
    $state.Search.Tag = $state
    $state.Search.Add_TextChanged({
            param($source, $evtArgs)
            $st = $source.Tag; $needle = $source.Text.Trim()
            foreach ($box in $st.Boxes) { $box.Visibility = if (-not $needle -or "$($box.Content)".IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' } }
            if ($needle) { foreach ($box in $st.Boxes) { $box.IsChecked = $box.Visibility -eq 'Visible' } }
            $missing = 0; foreach ($box in $st.Boxes) { if ($box.Visibility -eq 'Visible' -and -not $box.IsChecked) { $missing++ } }
            $st.All.IsChecked = ($missing -eq 0)
        })
    $apply = {
        param($st, [bool]$Clear)
        $filters = $st.Table.ExtendedProperties['fnsColFilter']
        $chosen = New-Object System.Collections.Generic.List[string]
        foreach ($box in $st.Boxes) { if ($box.Visibility -eq 'Visible' -and $box.IsChecked) { $chosen.Add("$($box.Tag)") } }
        $everything = -not $Clear -and $chosen.Count -eq $st.Boxes.Count
        if ($Clear -or $everything) { [void]$filters.Remove($st.ColName) }
        else {
            $col = "[$($st.ColName.Replace(']','\]'))]"
            $keys = New-Object System.Collections.Generic.List[string]
            foreach ($k in $chosen) { if ($k -ne '') { $keys.Add($k) } }
            $terms = New-Object System.Collections.Generic.List[string]
            if ($st.DataType -eq [double]) {
                if ($keys.Count) { $terms.Add("$col IN ($($keys.ToArray() -join ', '))") }
                if ($chosen.Contains('')) { $terms.Add("$col IS NULL") }
            } else {
                $list = New-Object System.Collections.Generic.List[string]
                foreach ($k in $keys) { $list.Add("'" + $k.Replace("'", "''") + "'") }
                if ($chosen.Contains('')) { $list.Add("''") }
                if ($list.Count) { $terms.Add("ISNULL($col, '') IN ($($list.ToArray() -join ', '))") }
            }
            $expr = if ($terms.Count) { $terms.ToArray() -join ' OR ' } else { '1 = 0' }
            $filters[$st.ColName] = @{ Expr = $expr; Chosen = (New-Object 'System.Collections.Generic.HashSet[string]' (, [string[]]$chosen.ToArray())) }
        }
        $st.Column.HeaderTemplate = Get-FNSHeaderTemplate -Active:($filters.ContainsKey($st.ColName))
        Set-FNSRowFilter $st.Table "$($st.Table.ExtendedProperties['fnsText'])"
        if ($ui.tabs.SelectedItem -and $ui.tabs.SelectedItem.Tag -eq $st.Table) { Set-FNSFilter }
        $st.Popup.IsOpen = $false
    }
    $state.Apply = $apply
    $border.FindName('btnOk').Tag = $state
    $border.FindName('btnClear').Tag = $state
    $border.FindName('btnOk').Add_Click({ param($source, $evtArgs) & $source.Tag.Apply $source.Tag $false })
    $border.FindName('btnClear').Add_Click({ param($source, $evtArgs) & $source.Tag.Apply $source.Tag $true })
    $border.Add_KeyDown({
            param($source, $evtArgs)
            if ($evtArgs.Key -eq 'Return') { $evtArgs.Handled = $true; & $source.Tag.Apply $source.Tag $false }
            elseif ($evtArgs.Key -eq 'Escape') { $evtArgs.Handled = $true; $source.Tag.Popup.IsOpen = $false }
        })
    $popup.IsOpen = $true
    [void]$state.Search.Focus()
}

function Set-FNSFilter {
    $tab = $ui.tabs.SelectedItem
    if (-not $tab -or -not ($tab.Tag -is [System.Data.DataTable])) { $ui.lblCount.Text = ''; $ui.txtFilter.IsEnabled = $false; return }
    $ui.txtFilter.IsEnabled = $true
    Set-FNSRowFilter $tab.Tag $ui.txtFilter.Text
    $ui.lblCount.Text = T 'lbl.rows' @($tab.Tag.DefaultView.Count, $tab.Tag.Rows.Count)
}

function Show-FNSData($Result) {
    $script:FNS_Inv = $Result.Inv
    $script:HasData = $true
    $selected = $ui.tabs.SelectedIndex
    foreach ($old in @($ui.tabs.Items | Where-Object { $_.Tag -is [System.Data.DataTable] })) { $ui.tabs.Items.Remove($old) }
    $insertAt = 0
    foreach ($name in $Result.DataTables.Keys) {
        $dt = $Result.DataTables[$name]
        $grid = New-FNSGrid -Table $dt -Overview:($name -eq (T 'tab.overview')) -Conflicts:($name -eq (T 'tab.conflicts'))
        $tab = New-Object System.Windows.Controls.TabItem
        $hdr = New-Object System.Windows.Controls.TextBlock
        $hdr.Text = if ($name -eq (T 'tab.overview')) { $name } else { "$name ($($dt.Rows.Count))" }
        $tab.Header = $hdr
        $tab.Content = $grid
        $tab.Tag = $dt
        $ui.tabs.Items.Insert($insertAt, $tab)
        $insertAt++
    }
    $ui.tabs.Visibility = 'Visible'
    $ui.lblEmpty.Visibility = 'Collapsed'
    $ui.tabs.SelectedIndex = if ($selected -ge 0 -and $selected -lt $ui.tabs.Items.Count) { $selected } else { 0 }
    $ui.lblGenerated.Text = T 'lbl.generated' $Result.Inv.Generated.ToString('yyyy-MM-dd HH:mm')
    foreach ($f in $Result.Inv.Firewalls) {
        if ($f.Errors -and -not $f.Version) { Set-Led $f.Firewall 'err' $f.ErrorText }
        elseif ($f.Errors) { Set-Led $f.Firewall 'warn' ("$($f.Model) $($f.Version)  ·  " + (T 'st.errors' $f.Errors)) }
        else { Set-Led $f.Firewall 'ok' "$($f.Model) $($f.Version)" }
    }
    Update-SpaceTree
    $ui.cmbWithin.ItemsSource = @((T 'find.allPools')) + @($Result.Inv.Pools | ForEach-Object { $_.Cidr })
    if (-not $ui.cmbWithin.Text) { $ui.cmbWithin.SelectedIndex = 0 }
    Update-ReservationGrid
    Show-FNSPlan
    Set-Busy $false $null
    Set-FNSFilter
}

# ---------------------------------------------------------------- jobs
function Start-FNSTest([string]$FwName) {
    if ($script:Job) { return }
    $script:TestingFw = $FwName
    Set-Led $FwName 'busy' (T 'job.test' $FwName)
    Start-FNSJob -Title (T 'job.test' $FwName) -Vars @{ FwName = $FwName } -Script @'
$fw = $null; foreach ($f in $Cfg.Firewalls) { if ($f.Name -eq $FwName) { $fw = $f } }
Test-FNSFirewall -Cfg $Cfg -Fw $fw
'@ -OnDone {
        param($out, $err)
        $name = $script:TestingFw
        if ($err) { Set-Led $name 'err' $err.Message } else { Set-Led $name 'ok' "$($out[0].Text)" }
    }
}

$script:ResultScript = @'
[pscustomobject]@{ Inv = $r.Inv; Tables = $r.Tables; DataTables = (Get-FNSDataTables $r.Tables) }
'@

function Start-FNSLoad {
    if ($script:Job) { return }
    if (-not @($cfg.Firewalls).Count) { Show-Msg (T 'msg.noFirewalls') (T 'title.settings') 'OK' 'Warning' | Out-Null; return }
    foreach ($fw in $cfg.Firewalls) { Set-Led $fw.Name 'busy' (T 'job.load') }
    Start-FNSJob -Title (T 'job.load') -Step 'load' -Script ("`$r = Invoke-FNSCollect -Cfg `$Cfg`n" + $script:ResultScript) -OnDone {
        param($out, $err)
        if ($err) {
            Set-Step 'load' 'error'
            foreach ($fw in $cfg.Firewalls) { Set-Led $fw.Name 'err' $err.Message }
            return
        }
        Set-Step 'load' 'done'
        $result = $out[0]
        Show-FNSData $result
        $nConf = @($result.Inv.Conflicts | Where-Object { $_.Severity -eq 'Conflict' }).Count
        $errs = 0; foreach ($f in $result.Inv.Firewalls) { $errs += $f.Errors }
        $text = T 'st.loaded' @($result.Inv.Entries.Count, $result.Inv.Vpns.Count, $nConf)
        if ($errs) { $text += '  ·  ' + (T 'st.errors' $errs); $ui.expLog.IsExpanded = $true }
        $ui.lblStatus.Text = $text
    }
}

function Start-FNSRebuild {
    Start-FNSJob -Title (T 'job.rebuild') -Script ("`$r = Update-FNSInventory -Cfg `$Cfg`n" + $script:ResultScript) -OnDone {
        param($out, $err)
        if (-not $err) { Show-FNSData $out[0] }
    }
}

# tables of the last load + the subnet plan shown in FIND_NETWORK
$script:ExportScript = @'
$tables = [ordered]@{}
foreach ($k in $script:FNS_Tables.Keys) { $tables[$k] = $script:FNS_Tables[$k] }
if ($PlanRows -and @($PlanRows).Count) { $tables[$PlanSheet] = @($PlanRows) }
Export-FNSExcel -Tables $tables -Path $ExportPath
'@

function Start-FNSExport([string]$Format) {
    if (-not $script:HasData) { Show-Msg (T 'msg.noData') (T 'title.error') 'OK' 'Warning' | Out-Null; return }
    $folder = Get-FNSOutputFolder $cfg
    $stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
    if ($Format -eq 'xlsx') {
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Filter = 'Excel (*.xlsx)|*.xlsx'; $dlg.InitialDirectory = $folder; $dlg.FileName = "fortiNetScope_$stamp.xlsx"
        if (-not $dlg.ShowDialog($Window)) { return }
        Start-FNSJob -Title (T 'job.export') -Vars @{ ExportPath = $dlg.FileName; PlanRows = (Get-FNSPlanExportRows); PlanSheet = (T 'sheet.plan') } -Script $script:ExportScript -OnDone {
            param($out, $err)
            if ($err) { return }
            $written = "$($out[0])"
            if ($written -notlike '*.xlsx') { Show-Msg (T 'msg.importExcel' $written) 'ImportExcel' 'OK' 'Warning' | Out-Null }
            else { try { Start-Process $written } catch { } }
        }
    } else {
        $target = Join-Path $folder "fortiNetScope_$stamp"
        Start-FNSJob -Title (T 'job.export') -Vars @{ ExportPath = $target; PlanRows = (Get-FNSPlanExportRows); PlanSheet = (T 'sheet.plan') } -Script ($script:ExportScript -replace 'Export-FNSExcel -Tables \$tables -Path', 'Export-FNSCsv -Tables $tables -Folder') -OnDone {
            param($out, $err)
            if (-not $err) { try { Start-Process "$($out[0])" } catch { } }
        }
    }
}

function Export-FNSFindTab {
    # FIND_NETWORK: subnet plan (with notes), networks found and reservations
    $tables = [ordered]@{}
    $planRows = Get-FNSPlanExportRows
    if ($planRows.Count) { $tables[(T 'sheet.plan')] = $planRows }
    $found = New-Object System.Collections.Generic.List[object]
    if ($ui.lbFound.ItemsSource) { foreach ($f in $ui.lbFound.ItemsSource) { $found.Add([pscustomobject]@{ Network = $f.Cidr; Detail = $f.Label }) } }
    if ($found.Count) { $tables[(T 'sheet.found')] = $found.ToArray() }
    $res = @(Read-FNSReservations $cfg | ForEach-Object { [pscustomobject]@{ Network = "$($_.Cidr)"; Note = "$($_.Note)"; Created = "$($_.Created)"; By = "$($_.By)" } })
    if ($res.Count) { $tables[(T 'tab.reserved')] = $res }
    if ($tables.Count -eq 0) { Show-Msg (T 'msg.nothingToExport') (T 'tab.find') | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'Excel (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv'
    $dlg.InitialDirectory = (Get-FNSOutputFolder $cfg)
    $base = if ($script:PlanBase) { '_' + ($script:PlanBase.Cidr -replace '[/\.]', '-') } else { '' }
    $dlg.FileName = ('fortiNetScope_plan{0}_{1:yyyy-MM-dd_HHmm}.xlsx' -f $base, (Get-Date))
    if (-not $dlg.ShowDialog($Window)) { return }
    try {
        if ($dlg.FileName -like '*.csv') { $written = Export-FNSCsv -Tables $tables -Folder ([IO.Path]::ChangeExtension($dlg.FileName, $null).TrimEnd('.')) }
        else { $written = Export-FNSExcel -Tables $tables -Path $dlg.FileName }
        if ("$written" -notlike '*.xlsx' -and $dlg.FileName -like '*.xlsx') { Show-Msg (T 'msg.importExcel' $written) 'ImportExcel' 'OK' 'Warning' | Out-Null }
        try { Start-Process "$written" } catch { }
    } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
}

function Export-FNSCurrentTab {
    $tab = $ui.tabs.SelectedItem
    if ($tab -eq $ui.tabFind) { Export-FNSFindTab; return }
    if (-not $tab -or -not ($tab.Tag -is [System.Data.DataTable])) { return }
    $dt = $tab.Tag
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'; $dlg.InitialDirectory = (Get-FNSOutputFolder $cfg)
    $dlg.FileName = '{0}_{1:yyyy-MM-dd_HHmm}.csv' -f ($tab.Header.Text -replace '\s*\(\d+\)$', ''), (Get-Date)
    if (-not $dlg.ShowDialog($Window)) { return }
    $cols = @($dt.Columns | Where-Object { -not $_.ColumnName.StartsWith('_') } | ForEach-Object { $_.ColumnName })
    $rows = foreach ($rv in $dt.DefaultView) {
        $h = [ordered]@{}
        foreach ($c in $cols) { $h[$c] = $rv[$c] }
        [pscustomobject]$h
    }
    try {
        @($rows) | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ';'
        $ui.lblStatus.Text = T 'log.csvSaved' $dlg.FileName
    } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
}

# ---------------------------------------------------------------- address map
function Get-ChildPrefix([int]$Prefix) { if ($Prefix -lt 16) { 16 } elseif ($Prefix -lt 24) { 24 } else { 0 } }

function New-SpaceNode([int64]$BlockStart, [int]$Prefix) {
    $size = Get-BlockSize $Prefix
    [int64]$blockEnd = $BlockStart + $size - 1
    $cp = Get-ChildPrefix $Prefix
    $childSize = if ($cp) { Get-BlockSize $cp } else { [int64]1 }
    $m = Measure-Usage $BlockStart $blockEnd $childSize
    $cidr = ('{0}/{1}' -f (ConvertFrom-IpInt $BlockStart), $Prefix)
    if ($m.Used -eq 0) { $state = T 'map.free'; $color = '#1E7B34' }
    elseif ($m.Used -ge $size) { $state = T 'map.full'; $color = '#B42318' }
    else {
        $color = '#B45309'
        $state = if ($cp) { T 'map.partChildren' @($m.Touched, ($size / $childSize), $cp) } else { T 'map.partAddr' @($m.Used, $size) }
    }
    $disc = $null
    foreach ($d in $script:FNS_Inv.Discouraged) { if ($d.Start -le $BlockStart -and $d.End -ge $blockEnd) { $disc = $d; break } }
    if ($disc) { $state += '  ' + (T 'map.disc') }
    $tb = New-Object System.Windows.Controls.TextBlock
    $tb.Text = ('{0} {1}' -f $cidr.PadRight(19), $state)
    $tb.Foreground = $Brush.ConvertFromString($color)
    $item = New-Object System.Windows.Controls.TreeViewItem
    $item.Header = $tb
    $item.Tag = [pscustomobject]@{ Start = $BlockStart; End = $blockEnd; Prefix = $Prefix; Cidr = $cidr; State = $state; Disc = $disc }
    if ($cp) { [void]$item.Items.Add('...') }
    $item
}

function Update-SpaceTree {
    $ui.tvSpace.Items.Clear()
    foreach ($p in $script:FNS_Inv.Pools) { [void]$ui.tvSpace.Items.Add((New-SpaceNode $p.Start $p.Prefix)) }
    $ui.txtNode.Text = T 'map.select'
    $ui.ccNode.Content = $null
    $ui.lbNodeFree.ItemsSource = $null
}

$ui.tvSpace.AddHandler([System.Windows.Controls.TreeViewItem]::ExpandedEvent, [System.Windows.RoutedEventHandler] {
        param($source, $evtArgs)
        $item = $evtArgs.OriginalSource
        if ($item.Items.Count -eq 1 -and $item.Items[0] -is [string]) {
            $Window.Cursor = [System.Windows.Input.Cursors]::Wait
            try {
                $item.Items.Clear()
                $t = $item.Tag
                $cp = Get-ChildPrefix $t.Prefix
                $cs = Get-BlockSize $cp
                $n = [int]((Get-BlockSize $t.Prefix) / $cs)
                for ($i = 0; $i -lt $n; $i++) { [void]$item.Items.Add((New-SpaceNode ($t.Start + [int64]$i * $cs) $cp)) }
            } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
            finally { $Window.Cursor = $null }
        }
    })

$ui.tvSpace.Add_SelectedItemChanged({
        $item = $ui.tvSpace.SelectedItem
        if (-not $item -or -not $item.Tag) { return }
        $t = $item.Tag
        try {
            $text = "$($t.Cidr)  ·  $($t.State)"
            if ($t.Disc) { $text += "`n" + (T 'map.discNote' @($t.Disc.Cidr, $t.Disc.Note)) }
            $ui.txtNode.Text = $text
            $rows = New-Object System.Collections.Generic.List[object]
            foreach ($e in $script:FNS_Inv.Entries) {
                if ($e.Role -in $script:FNS_UsedRoles -and $e.Start -le $t.End -and $t.Start -le $e.End) {
                    $rows.Add([pscustomobject]@{ Network = $e.Network; Firewall = $e.Firewall; Category = $e.Category; Role = $e.Role; Object = $e.Object; Detail = $e.Detail; _Start = [double]$e.Start; _End = [double]$e.End })
                }
            }
            $ui.ccNode.Content = New-FNSGrid -Table (ConvertTo-FNSDataTable $rows.ToArray())
            $free = Get-FreeCidrs $t.Start $t.End
            $lines = New-Object System.Collections.Generic.List[string]
            foreach ($f in $free) { if ($lines.Count -ge 500) { break }; $lines.Add(('{0} {1}' -f $f.Cidr.PadRight(20), (T 'map.addresses' (Get-BlockSize $f.Prefix)))) }
            $ui.lbNodeFree.ItemsSource = $lines.ToArray()
        } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
    })

# ---------------------------------------------------------------- find a network / reservations
$ui.cmbPrefix.ItemsSource = @(8..30)
$ui.cmbPrefix.SelectedItem = 24

function Update-ReservationGrid {
    $rows = @(Read-FNSReservations $cfg | ForEach-Object { [pscustomobject]@{ Network = "$($_.Cidr)"; Note = "$($_.Note)"; Created = "$($_.Created)"; By = "$($_.By)" } })
    if ($rows.Count) { $dt = ConvertTo-FNSDataTable $rows }
    else {
        $dt = New-Object System.Data.DataTable
        foreach ($c in 'Network', 'Note', 'Created', 'By') { [void]$dt.Columns.Add((Get-FNSHeader $c), [string]) }
    }
    $script:ResGrid = New-FNSGrid -Table $dt
    $ui.ccRes.Content = $script:ResGrid
}

# ---------------------------------------------------------------- hosts -> size, subnet planner
$ui.cmbGrowth.SelectedIndex = 1

function Get-FNSPrefixForHosts([int64]$Hosts) {
    for ($p = 30; $p -ge 8; $p--) { if (((Get-BlockSize $p) - 2) -ge $Hosts) { return $p } }
    8
}

function Update-FNSHostsSize {
    $h = 0
    if (-not [int]::TryParse("$($ui.txtHosts.Text)".Trim(), [ref]$h) -or $h -le 0) { $ui.lblHostsResult.Text = ''; return }
    $growth = 0; [void][int]::TryParse("$($ui.cmbGrowth.SelectedItem.Tag)", [ref]$growth)
    [int64]$needed = [math]::Ceiling($h * (1 + $growth / 100.0))
    $p = Get-FNSPrefixForHosts $needed
    $ui.cmbPrefix.SelectedItem = $p
    $ui.lblHostsResult.Text = T 'find.hostsResult' @($needed, $p, ((Get-BlockSize $p) - 2))
}
$ui.txtHosts.Add_TextChanged({ Update-FNSHostsSize })
$ui.cmbGrowth.Add_SelectionChanged({ Update-FNSHostsSize })
$ui.txtHosts.Add_KeyDown({
        param($source, $evtArgs)
        if ($evtArgs.Key -eq 'Return') { $ui.btnFind.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent))) }
    })

$script:PlanBase = $null
$script:PlanLeaves = New-Object System.Collections.Generic.List[object]

function Show-FNSPlan {
    if (-not $script:PlanBase) { $ui.dgPlan.ItemsSource = $null; $ui.lblPlanInfo.Text = ''; return }
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($leaf in ($script:PlanLeaves | Sort-Object Start)) {
        [int64]$size = Get-BlockSize $leaf.Prefix
        [int64]$leafEnd = $leaf.Start + $size - 1
        $usable = if ($leaf.Prefix -ge 32) { 1 } elseif ($leaf.Prefix -eq 31) { 2 } else { $size - 2 }
        [int64]$firstIp = if ($leaf.Prefix -ge 31) { $leaf.Start } else { $leaf.Start + 1 }
        [int64]$lastIp = if ($leaf.Prefix -ge 31) { $leafEnd } else { $leafEnd - 1 }
        $status = ''; $color = ''
        if ($script:HasData -and $script:FNS_Inv) {
            $m = Measure-Usage $leaf.Start $leafEnd 1
            $users = New-Object System.Collections.Generic.List[string]
            foreach ($e in $script:FNS_Inv.Entries) {
                if ($e.Role -in $script:FNS_UsedRoles -and $e.Start -le $leafEnd -and $leaf.Start -le $e.End) {
                    $users.Add(('{0} {1} {2}' -f $e.Network, $e.Firewall, $e.Object).Trim())
                    if ($users.Count -ge 3) { $users.Add('...'); break }
                }
            }
            if ($m.Used -eq 0) { $status = T 'map.free'; $color = 'green' }
            elseif ($m.Used -ge $size) { $status = T 'plan.used' ($users -join ', '); $color = 'red' }
            else { $status = T 'plan.partial' ($users -join ', '); $color = 'amber' }
            foreach ($d in $script:FNS_Inv.Discouraged) { if ($d.Start -le $leafEnd -and $leaf.Start -le $d.End) { $status += '  ' + (T 'map.disc'); if ($color -eq 'green') { $color = 'amber' }; break } }
        }
        $rows.Add([pscustomobject]@{
                Key = "$($leaf.Start)/$($leaf.Prefix)"
                Subnet = ('{0}/{1}' -f (ConvertFrom-IpInt $leaf.Start), $leaf.Prefix)
                Netmask = (ConvertFrom-IpInt ([int64]4294967295 - ($size - 1)))
                Range = ('{0} - {1}' -f (ConvertFrom-IpInt $firstIp), (ConvertFrom-IpInt $lastIp))
                Usable = "$usable"
                Status = $status; Color = $color; Note = "$($leaf.Note)"
                CanDivide = ($leaf.Prefix -lt 30)
                CanJoin = ($leaf.Prefix -gt $script:PlanBase.Prefix)
            })
    }
    $ui.dgPlan.ItemsSource = $rows.ToArray()
    $info = T 'plan.info' @($script:PlanBase.Cidr, $rows.Count)
    if ($script:PlanSaved) { $info += '   ' + (T 'plan.savedInfo' $script:PlanSaved) }
    $ui.lblPlanInfo.Text = $info
}

# plans are saved in plans.json next to the script (one entry per base network: subnets and notes)
$script:PlanFile = Join-Path $AppDir 'plans.json'
$script:PlanSaved = ''

function Read-FNSPlans {
    $all = @{}
    if (Test-Path $script:PlanFile) {
        $obj = Get-Content -Path $script:PlanFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($obj) { foreach ($prop in $obj.PSObject.Properties) { $all[$prop.Name] = $prop.Value } }
    }
    $all
}

function Save-FNSPlan {
    if (-not $script:PlanBase) { return }
    $all = Read-FNSPlans
    $leaves = New-Object System.Collections.Generic.List[object]
    foreach ($leaf in ($script:PlanLeaves | Sort-Object Start)) {
        $leaves.Add([pscustomobject]@{ Subnet = ('{0}/{1}' -f (ConvertFrom-IpInt $leaf.Start), $leaf.Prefix); Note = "$($leaf.Note)" })
    }
    $script:PlanSaved = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    $all[$script:PlanBase.Cidr] = [pscustomobject]@{ Updated = $script:PlanSaved; Leaves = $leaves.ToArray() }
    try { $all | ConvertTo-Json -Depth 6 | Set-Content -Path $script:PlanFile -Encoding UTF8 }
    catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
}

function Remove-FNSPlan {
    if (-not $script:PlanBase -or -not (Test-Path $script:PlanFile)) { return }
    $all = Read-FNSPlans
    if ($all.ContainsKey($script:PlanBase.Cidr)) {
        $all.Remove($script:PlanBase.Cidr)
        $all | ConvertTo-Json -Depth 6 | Set-Content -Path $script:PlanFile -Encoding UTF8
    }
}

function Get-FNSPlanExportRows {
    $out = New-Object System.Collections.Generic.List[object]
    $rows = $ui.dgPlan.ItemsSource
    if ($rows) {
        foreach ($r in $rows) {
            $out.Add([pscustomobject]@{ Subnet = $r.Subnet; Netmask = $r.Netmask; UsableRange = $r.Range; Hosts = [double]$r.Usable; Note = $r.Note; Status = $r.Status })
        }
    }
    , $out.ToArray()
}

function Open-FNSPlan([string]$Text) {
    $n = ConvertTo-Net $Text
    if (-not $n -or $n.Prefix -lt 8) { Show-Msg (T 'msg.badCidr' $Text) (T 'title.error') 'OK' 'Warning' | Out-Null; return }
    $script:PlanBase = $n
    $ui.txtPlanBase.Text = $n.Cidr
    $script:PlanLeaves.Clear()
    $script:PlanSaved = ''
    $saved = (Read-FNSPlans)[$n.Cidr]
    if ($saved) {
        foreach ($sl in $saved.Leaves) {
            $ln = ConvertTo-Net "$($sl.Subnet)"
            if ($ln -and $ln.Start -ge $n.Start -and $ln.End -le $n.End) { $script:PlanLeaves.Add([pscustomobject]@{ Start = [int64]$ln.Start; Prefix = [int]$ln.Prefix; Note = "$($sl.Note)" }) }
        }
        if ((Get-NetTotal $script:PlanLeaves) -ne (Get-BlockSize $n.Prefix)) { $script:PlanLeaves.Clear() }   # damaged entry: start again
        else { $script:PlanSaved = "$($saved.Updated)" }
    }
    if ($script:PlanLeaves.Count -eq 0) { $script:PlanLeaves.Add([pscustomobject]@{ Start = [int64]$n.Start; Prefix = [int]$n.Prefix; Note = '' }) }
    Show-FNSPlan
}

function Find-FNSPlanLeaf([string]$Key) {
    foreach ($leaf in $script:PlanLeaves) { if ("$($leaf.Start)/$($leaf.Prefix)" -eq $Key) { return $leaf } }
    $null
}

function Invoke-FNSPlanDivide([string]$Key) {
    $leaf = Find-FNSPlanLeaf $Key
    if (-not $leaf -or $leaf.Prefix -ge 30) { return }
    [void]$script:PlanLeaves.Remove($leaf)
    $half = Get-BlockSize ($leaf.Prefix + 1)
    $script:PlanLeaves.Add([pscustomobject]@{ Start = [int64]$leaf.Start; Prefix = [int]($leaf.Prefix + 1); Note = '' })
    $script:PlanLeaves.Add([pscustomobject]@{ Start = [int64]($leaf.Start + $half); Prefix = [int]($leaf.Prefix + 1); Note = '' })
    Save-FNSPlan
    Show-FNSPlan
}

function Invoke-FNSPlanJoin([string]$Key) {
    $leaf = Find-FNSPlanLeaf $Key
    if (-not $leaf -or $leaf.Prefix -le $script:PlanBase.Prefix) { return }
    $parentPrefix = $leaf.Prefix - 1
    [int64]$parentSize = Get-BlockSize $parentPrefix
    [int64]$parentStart = $leaf.Start - ($leaf.Start % $parentSize)
    [int64]$parentEnd = $parentStart + $parentSize - 1
    foreach ($old in @($script:PlanLeaves | Where-Object { $_.Start -ge $parentStart -and $_.Start -le $parentEnd })) { [void]$script:PlanLeaves.Remove($old) }
    $script:PlanLeaves.Add([pscustomobject]@{ Start = $parentStart; Prefix = [int]$parentPrefix; Note = "$($leaf.Note)" })
    Save-FNSPlan
    Show-FNSPlan
}

$ui.dgPlan.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler] {
        param($source, $evtArgs)
        $btn = $evtArgs.OriginalSource
        if (-not ($btn -is [System.Windows.Controls.Button]) -or -not $btn.Tag) { return }
        try {
            if ($btn.Uid -eq 'divide') { Invoke-FNSPlanDivide "$($btn.Tag)" } elseif ($btn.Uid -eq 'join') { Invoke-FNSPlanJoin "$($btn.Tag)" }
        } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
    })
$ui.dgPlan.Add_SelectionChanged({
        $row = $ui.dgPlan.SelectedItem
        if ($row -and $row.Subnet) { $ui.txtResCidr.Text = $row.Subnet; if ($row.Note) { $ui.txtResNote.Text = $row.Note } }
    })
$ui.btnPlanLoad.Add_Click({ try { Open-FNSPlan $ui.txtPlanBase.Text } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null } })
$ui.btnPlanReset.Add_Click({ if ($script:PlanBase) { Remove-FNSPlan; Open-FNSPlan $script:PlanBase.Cidr } })
$ui.dgPlan.Add_CellEditEnding({
        param($source, $evtArgs)
        if ("$($evtArgs.EditAction)" -ne 'Commit') { return }
        $row = $evtArgs.Row.Item
        $box = $evtArgs.EditingElement
        if (-not $row -or -not ($box -is [System.Windows.Controls.TextBox])) { return }
        $leaf = Find-FNSPlanLeaf "$($row.Key)"
        if ($leaf) { $leaf.Note = $box.Text.Trim(); Save-FNSPlan }
    })
$ui.btnPlanExport.Add_Click({ Export-FNSFindTab })
$ui.btnPlanReserve.Add_Click({
        try {
            $existing = New-Object 'System.Collections.Generic.HashSet[string]'
            foreach ($r in (Read-FNSReservations $cfg)) { [void]$existing.Add("$($r.Cidr)") }
            $todo = New-Object System.Collections.Generic.List[object]
            foreach ($leaf in ($script:PlanLeaves | Sort-Object Start)) {
                $cidr = ('{0}/{1}' -f (ConvertFrom-IpInt $leaf.Start), $leaf.Prefix)
                if ("$($leaf.Note)" -and -not $existing.Contains($cidr)) { $todo.Add([pscustomobject]@{ Cidr = $cidr; Note = "$($leaf.Note)"; Start = $leaf.Start; End = $leaf.Start + (Get-BlockSize $leaf.Prefix) - 1 }) }
            }
            if ($todo.Count -eq 0) { Show-Msg (T 'msg.planNothing') (T 'btn.planReserve') | Out-Null; return }
            $over = New-Object System.Collections.Generic.List[string]
            if ($script:FNS_Inv) {
                foreach ($t in $todo) {
                    foreach ($e in $script:FNS_Inv.Entries) { if ($e.Role -in $script:FNS_UsedRoles -and $e.Start -le $t.End -and $t.Start -le $e.End) { $over.Add("$($t.Cidr): $($e.Network) $($e.Firewall) $($e.Object)"); break } }
                }
            }
            $extra = if ($over.Count) { T 'msg.planOverlap' ($over -join "`n") } else { '' }
            if ((Show-Msg (T 'msg.planReserve' @($todo.Count, $extra)) (T 'btn.planReserve') 'YesNo' 'Question') -ne 'Yes') { return }
            $list = New-Object System.Collections.Generic.List[object]
            foreach ($r in (Read-FNSReservations $cfg)) { $list.Add($r) }
            foreach ($t in $todo) { $list.Add([pscustomobject]@{ Cidr = $t.Cidr; Note = $t.Note; Created = (Get-Date).ToString('yyyy-MM-dd HH:mm'); By = $env:USERNAME }) }
            Save-FNSReservations $cfg $list
            Write-FNSLog (T 'st.reserved' (($todo | ForEach-Object { $_.Cidr }) -join ', '))
            Update-ReservationGrid
            if ($script:HasData) { Start-FNSRebuild }
        } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
    })
$ui.btnToPlan.Add_Click({ if ($ui.txtResCidr.Text.Trim()) { try { Open-FNSPlan $ui.txtResCidr.Text } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null } } })
$ui.txtPlanBase.Add_KeyDown({
        param($source, $evtArgs)
        if ($evtArgs.Key -eq 'Return') { $ui.btnPlanLoad.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent))) }
    })

$ui.btnFind.Add_Click({
        if (-not $script:HasData) { Show-Msg (T 'msg.noData') (T 'title.error') 'OK' 'Warning' | Out-Null; return }
        try {
            $p = [int]$ui.cmbPrefix.SelectedItem
            $w = "$($ui.cmbWithin.Text)".Trim()
            if (-not $w -or $w -eq (T 'find.allPools')) { $within = $script:FNS_Inv.Pools }
            else {
                $n = ConvertTo-Net $w
                if (-not $n) { Show-Msg (T 'msg.badCidr' $w) (T 'title.error') 'OK' 'Warning' | Out-Null; return }
                $within = New-Object System.Collections.Generic.List[object]; $within.Add($n)
            }
            $cnt = 10; [void][int]::TryParse($ui.txtFindCount.Text, [ref]$cnt); if ($cnt -lt 1) { $cnt = 1 }
            $res = Find-FNSFreeNetworks -Prefix $p -Within $within -AvoidDiscouraged ([bool]$ui.chkAvoid.IsChecked) -Count $cnt
            $ui.lbFound.ItemsSource = $res.ToArray()
            $ui.lblStatus.Text = T 'find.found' @($res.Count, $p)
        } catch { Show-Msg (Format-FNSError $_) (T 'title.error') 'OK' 'Error' | Out-Null }
    })
$ui.lbFound.Add_SelectionChanged({ if ($ui.lbFound.SelectedItem) { $ui.txtResCidr.Text = $ui.lbFound.SelectedItem.Cidr; $ui.txtPlanBase.Text = $ui.lbFound.SelectedItem.Cidr } })

$ui.btnReserve.Add_Click({
        if (-not $script:HasData) { Show-Msg (T 'msg.noData') (T 'title.error') 'OK' 'Warning' | Out-Null; return }
        $n = ConvertTo-Net $ui.txtResCidr.Text
        if (-not $n) { Show-Msg (T 'msg.badCidr' $ui.txtResCidr.Text) (T 'title.error') 'OK' 'Warning' | Out-Null; return }
        $note = $ui.txtResNote.Text.Trim()
        if (-not $note) { Show-Msg (T 'msg.noteRequired') (T 'btn.reserve') 'OK' 'Warning' | Out-Null; return }
        $over = New-Object System.Collections.Generic.List[string]
        foreach ($e in $script:FNS_Inv.Entries) {
            if ($e.Role -in $script:FNS_UsedRoles -and $e.Start -le $n.End -and $n.Start -le $e.End) { if ($over.Count -lt 10) { $over.Add("$($e.Network)  $($e.Firewall)  $($e.Category) $($e.Object)") } }
        }
        if ($over.Count) {
            if ((Show-Msg (T 'msg.overlap' @($n.Cidr, ($over -join "`n"))) (T 'btn.reserve') 'YesNo' 'Warning') -ne 'Yes') { return }
        }
        $list = New-Object System.Collections.Generic.List[object]
        foreach ($r in (Read-FNSReservations $cfg)) { $list.Add($r) }
        $list.Add([pscustomobject]@{ Cidr = $n.Cidr; Note = $note; Created = (Get-Date).ToString('yyyy-MM-dd HH:mm'); By = $env:USERNAME })
        Save-FNSReservations $cfg $list
        $ui.txtResNote.Clear()
        Write-FNSLog (T 'st.reserved' $n.Cidr)
        Start-FNSRebuild
    })

$ui.btnResDelete.Add_Click({
        if (-not $script:ResGrid) { return }
        $item = $script:ResGrid.SelectedItem
        if (-not $item) { $cell = @($script:ResGrid.SelectedCells) | Select-Object -First 1; if ($cell) { $item = $cell.Item } }
        if (-not ($item -is [System.Data.DataRowView])) { return }
        $cidr = "$($item[(Get-FNSHeader 'Network')])"; $created = "$($item[(Get-FNSHeader 'Created')])"
        if ((Show-Msg (T 'msg.deleteRes' $cidr) (T 'res.title') 'YesNo' 'Question') -ne 'Yes') { return }
        $list = @(Read-FNSReservations $cfg | Where-Object { -not ("$($_.Cidr)" -eq $cidr -and "$($_.Created)" -eq $created) })
        Save-FNSReservations $cfg $list
        Write-FNSLog (T 'st.resDeleted' $cidr)
        Update-ReservationGrid
        if ($script:HasData) { Start-FNSRebuild }
    })

# ---------------------------------------------------------------- settings window
$script:SettingsXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="{{title.settings}}" Width="880" Height="700" WindowStartupLocation="CenterOwner" Background="#F3F4F6" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
@@STYLES@@
  </Window.Resources>
  <DockPanel Margin="12">
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <TextBlock x:Name="lblCfgPath" Foreground="#8A94A6" Margin="0,0,16,0"/>
      <Button x:Name="btnSave" Content="{{btn.save}}" Style="{StaticResource PrimaryButton}" IsDefault="True"/>
      <Button x:Name="btnCancel" Content="{{btn.cancel}}" IsCancel="True"/>
    </StackPanel>
    <GroupBox DockPanel.Dock="Top" Header="{{set.firewalls}}">
      <Grid Height="215">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="200"/>
          <ColumnDefinition Width="14"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <DockPanel Grid.Column="0">
          <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="0,6,0,0">
            <Button x:Name="btnFwNew" Content="{{btn.new}}" Margin="0"/>
            <Button x:Name="btnFwDel" Content="{{btn.remove}}"/>
          </StackPanel>
          <ListBox x:Name="lbFw" DisplayMemberPath="Name" FontWeight="Normal" BorderBrush="#C9D2DE"/>
        </DockPanel>
        <Grid Grid.Column="2">
          <Grid.ColumnDefinitions><ColumnDefinition Width="170"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <Grid.RowDefinitions>
            <RowDefinition Height="30"/><RowDefinition Height="30"/><RowDefinition Height="30"/><RowDefinition Height="30"/>
            <RowDefinition Height="30"/><RowDefinition Height="Auto"/><RowDefinition Height="30"/>
          </Grid.RowDefinitions>
          <TextBlock Grid.Row="0" Text="{{set.name}}" FontWeight="Normal"/>
          <TextBox x:Name="txtFwName" Grid.Row="0" Grid.Column="1"/>
          <TextBlock Grid.Row="1" Text="{{set.host}}" FontWeight="Normal"/>
          <TextBox x:Name="txtFwHost" Grid.Row="1" Grid.Column="1"/>
          <TextBlock Grid.Row="2" Text="{{set.port}}" FontWeight="Normal"/>
          <TextBox x:Name="txtFwPort" Grid.Row="2" Grid.Column="1" Width="80" HorizontalAlignment="Left"/>
          <TextBlock Grid.Row="3" Text="{{set.vdoms}}" FontWeight="Normal"/>
          <TextBox x:Name="txtFwVdoms" Grid.Row="3" Grid.Column="1"/>
          <TextBlock Grid.Row="4" Text="{{set.token}}" FontWeight="Normal"/>
          <PasswordBox x:Name="pwdFwToken" Grid.Row="4" Grid.Column="1"/>
          <TextBlock x:Name="lblTokenState" Grid.Row="5" Grid.Column="1" Foreground="#5B6B80" FontWeight="Normal" Margin="0,2,0,4"/>
          <CheckBox x:Name="chkFwSkipCert" Grid.Row="6" Grid.Column="1" Content="{{set.skipCert}}"/>
        </Grid>
      </Grid>
    </GroupBox>
    <GroupBox DockPanel.Dock="Top">
      <GroupBox.Header><TextBlock Text="{{set.output}}"/></GroupBox.Header>
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="170"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition Height="30"/><RowDefinition Height="30"/></Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Text="{{set.output}}" FontWeight="Normal"/>
        <TextBox x:Name="txtOutput" Grid.Row="0" Grid.Column="1"/>
        <TextBlock Grid.Row="1" Text="{{set.reserved}}" FontWeight="Normal"/>
        <TextBox x:Name="txtReserved" Grid.Row="1" Grid.Column="1"/>
      </Grid>
    </GroupBox>
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="220"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <GroupBox Grid.Column="0">
        <GroupBox.Header><TextBlock Text="{{set.pools}}"/></GroupBox.Header>
        <TextBox x:Name="txtPools" Height="Auto" AcceptsReturn="True" FontFamily="Consolas" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto"/>
      </GroupBox>
      <GroupBox Grid.Column="1" Margin="0,0,0,6">
        <GroupBox.Header><TextBlock Text="{{set.disc}}"/></GroupBox.Header>
        <TextBox x:Name="txtDisc" Height="Auto" AcceptsReturn="True" FontFamily="Consolas" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto"/>
      </GroupBox>
    </Grid>
  </DockPanel>
</Window>
'@

function Save-SettingsCurrent {
    $f = $script:SetCurrent; $sc = $script:SC
    if (-not $f) { return }
    $f.Name = $sc.txtFwName.Text.Trim()
    $f.Host = $sc.txtFwHost.Text.Trim()
    $p = 443; [void][int]::TryParse($sc.txtFwPort.Text, [ref]$p); $f.Port = $p
    $f.Vdoms = @($sc.txtFwVdoms.Text.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($f.Vdoms.Count -eq 0) { $f.Vdoms = @('root') }
    $f.SkipCertCheck = [bool]$sc.chkFwSkipCert.IsChecked
    if ($sc.pwdFwToken.Password) { $f.TokenEnc = Protect-FNSToken $sc.pwdFwToken.Password; $sc.pwdFwToken.Clear() }
}

function Show-SettingsCurrent {
    $f = $script:SetCurrent; $sc = $script:SC
    foreach ($n in 'txtFwName', 'txtFwHost', 'txtFwPort', 'txtFwVdoms', 'pwdFwToken', 'chkFwSkipCert') { $sc[$n].IsEnabled = [bool]$f }
    if (-not $f) { $sc.lblTokenState.Text = ''; return }
    $sc.txtFwName.Text = $f.Name; $sc.txtFwHost.Text = $f.Host; $sc.txtFwPort.Text = "$($f.Port)"
    $sc.txtFwVdoms.Text = (@($f.Vdoms) -join ', '); $sc.chkFwSkipCert.IsChecked = [bool]$f.SkipCertCheck
    $sc.pwdFwToken.Clear()
    $sc.lblTokenState.Text = if ($f.TokenEnc) { T 'set.tokenSaved' } else { T 'set.tokenNone' }
}

function Show-Settings {
    $s = Import-FNSXaml ($script:SettingsXaml.Replace('@@STYLES@@', $script:StylesXaml))
    $script:SW = $s.Window; $script:SC = $s.Ui
    $script:SW.Owner = $Window
    $script:SetFws = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    $script:SetCurrent = $null
    foreach ($f in $cfg.Firewalls) {
        $script:SetFws.Add([pscustomobject]@{ Name = $f.Name; Host = $f.Host; Port = $f.Port; Vdoms = @($f.Vdoms); TokenEnc = $f.TokenEnc; SkipCertCheck = $f.SkipCertCheck })
    }
    $sc = $script:SC
    $sc.lbFw.ItemsSource = $script:SetFws
    $sc.txtPools.Text = (@($cfg.Pools) -join "`r`n")
    $sc.txtDisc.Text = (@($cfg.Discouraged) -join "`r`n")
    $sc.txtOutput.Text = "$($cfg.OutputFolder)"
    $sc.txtReserved.Text = "$($cfg.ReservedFile)"
    $sc.lblCfgPath.Text = $ConfigPath
    $sc.lbFw.Add_SelectionChanged({
            Save-SettingsCurrent
            $script:SetCurrent = $script:SC.lbFw.SelectedItem
            Show-SettingsCurrent
            $script:SC.lbFw.Items.Refresh()
        })
    $sc.btnFwNew.Add_Click({
            Save-SettingsCurrent
            $n = [pscustomobject]@{ Name = 'FGT-NEW'; Host = ''; Port = 443; Vdoms = @('root'); TokenEnc = ''; SkipCertCheck = $true }
            $script:SetFws.Add($n); $script:SC.lbFw.SelectedItem = $n
        })
    $sc.btnFwDel.Add_Click({
            $f = $script:SC.lbFw.SelectedItem
            if ($f) { $script:SetCurrent = $null; [void]$script:SetFws.Remove($f); Show-SettingsCurrent }
        })
    $sc.btnSave.Add_Click({
            Save-SettingsCurrent
            $sc = $script:SC
            $pools = @($sc.txtPools.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $bad = @($pools | Where-Object { -not (ConvertTo-Net $_) })
            if ($bad.Count) { [void][System.Windows.MessageBox]::Show($script:SW, (T 'msg.badPools' ($bad -join ', ')), (T 'title.settings')); return }
            $cfg.Firewalls = @($script:SetFws | Where-Object { $_.Name -and $_.Host } | ForEach-Object { ConvertTo-FNSFirewall $_ })
            $cfg.Pools = $pools
            $cfg.Discouraged = @($sc.txtDisc.Text -split "`r?`n" | Where-Object { $_.Trim() })
            $cfg.OutputFolder = $sc.txtOutput.Text.Trim()
            $cfg.ReservedFile = $(if ($sc.txtReserved.Text.Trim()) { $sc.txtReserved.Text.Trim() } else { 'reserved.json' })
            Save-FNSConfig $cfg $ConfigPath
            $script:SW.DialogResult = $true
        })
    if ($script:SetFws.Count -gt 0) { $sc.lbFw.SelectedIndex = 0 } else { Show-SettingsCurrent }
    if ([bool]$script:SW.ShowDialog()) {
        $script:StepState = @{}
        Update-FirewallPanel
        Update-ReservationGrid
    }
}

# ---------------------------------------------------------------- updates
function Open-FNSLink([string]$Url) { try { Start-Process $Url } catch { Show-Msg $_.Exception.Message (T 'title.error') 'OK' 'Error' | Out-Null } }

function Start-FNSUpdateCheck {
    # Help > Check for updates: always answers (new / latest / error)
    if ($script:Job) { return }
    Start-FNSJob -Title (T 'upd.checking') -Vars @{ FNSRepo = $FNS_Repo } -Script 'Get-FNSLatestRelease -Repo $FNSRepo' -OnDone {
        param($out, $err)
        if ($err) {
            if ((Show-Msg (T 'upd.error' $err.Message) (T 'title.updates') 'YesNo' 'Warning') -eq 'Yes') { Open-FNSLink $FNS_Links.Releases }
            return
        }
        $latest = @($out)[-1]
        $cmp = Compare-FNSVersion $latest.Version $FNS_Version
        if ($cmp -gt 0) {
            if ((Show-Msg (T 'upd.new' @($latest.Version, $FNS_Version)) (T 'title.updates') 'YesNo' 'Information') -eq 'Yes') { Open-FNSLink $(if ($latest.Url) { $latest.Url } else { $FNS_Links.Releases }) }
        }
        elseif ($cmp -lt 0) { Show-Msg (T 'upd.ahead' @($FNS_Version, $latest.Version)) (T 'title.updates') | Out-Null }
        else { Show-Msg (T 'upd.latest' $FNS_Version) (T 'title.updates') | Out-Null }
        $ui.lblStatus.Text = T 'st.ready'
    }
}

function Start-FNSStartupUpdateCheck {
    <#
        At startup (CheckUpdatesAtStartup, default true): asks GitHub for the latest release in a separate
        runspace, without blocking the window. Says something only when a newer version exists.
    #>
    if (-not $cfg.CheckUpdatesAtStartup) { return }
    try {
        $ps = [powershell]::Create()
        [void]$ps.AddScript({
                param($Repo)
                [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
                try { [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } catch { }
                $release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ 'User-Agent' = 'fortiNetScope'; Accept = 'application/vnd.github+json' } -TimeoutSec 10 -UseBasicParsing
                [pscustomobject]@{ Version = ("$($release.tag_name)" -replace '^[vV]', ''); Url = "$($release.html_url)" }
            }).AddArgument($FNS_Repo)
        $script:UpdCheck = @{ PS = $ps; Handle = $ps.BeginInvoke() }
    }
    catch { return }
    $updTimer = New-Object System.Windows.Threading.DispatcherTimer
    $updTimer.Interval = [TimeSpan]::FromMilliseconds(500)
    $updTimer.Add_Tick({
            param($source, $evtArgs)
            $check = $script:UpdCheck
            if (-not $check -or -not $check.Handle.IsCompleted) { return }
            $source.Stop(); $script:UpdCheck = $null
            $latest = $null
            try { $latest = @($check.PS.EndInvoke($check.Handle))[-1] } catch { }   # offline, proxy, GitHub limits: silent
            try { $check.PS.Dispose() } catch { }
            if (-not $latest -or -not $latest.Version) { return }
            if ((Compare-FNSVersion $latest.Version $FNS_Version) -gt 0) {
                if ((Show-Msg (T 'upd.new' @($latest.Version, $FNS_Version)) (T 'title.updates') 'YesNo' 'Information') -eq 'Yes') { Open-FNSLink $(if ($latest.Url) { $latest.Url } else { $FNS_Links.Releases }) }
            }
        })
    $updTimer.Start()
}

# ---------------------------------------------------------------- events
$ui.runVersion.Text = "fortiNetScope $FNS_Version"
$ui.lnkAuthor.Add_Click({ try { Start-Process $FNS_Links.Author } catch { } })
$ui.cmbLang.SelectedIndex = if ($cfg.Language -eq 'it') { 1 } else { 0 }
$ui.cmbLang.Add_SelectionChanged({
        $lang = "$($ui.cmbLang.SelectedItem.Tag)"
        if ($lang -and $lang -ne $cfg.Language) {
            $cfg.Language = $lang
            try { Save-FNSConfig $cfg $ConfigPath } catch { }
            Show-Msg (T 'msg.restart') (T 'title.language') | Out-Null
        }
    })
$ui.btnLoad.Add_Click({ Start-FNSLoad })
$ui.btnStop.Add_Click({
        if ($script:Job) { $script:Job.Cancelled = $true; [void]$script:Job.PS.BeginStop($null, $null) }
    })
$ui.btnSettings.Add_Click({ Show-Settings })
$ui.miSettings.Add_Click({ Show-Settings })
$ui.btnXlsx.Add_Click({ Start-FNSExport 'xlsx' })
$ui.miExportXlsx.Add_Click({ Start-FNSExport 'xlsx' })
$ui.btnCsvAll.Add_Click({ Start-FNSExport 'csv' })
$ui.miExportCsv.Add_Click({ Start-FNSExport 'csv' })
$ui.btnTab.Add_Click({ Export-FNSCurrentTab })
$ui.miExportTab.Add_Click({ Export-FNSCurrentTab })
$ui.btnFolder.Add_Click({ try { Start-Process (Get-FNSOutputFolder $cfg) } catch { } })
$ui.miFolder.Add_Click({ try { Start-Process (Get-FNSOutputFolder $cfg) } catch { } })
$ui.miExit.Add_Click({ $Window.Close() })
$ui.miDocs.Add_Click({ Open-FNSLink $FNS_Links.Repo })
$ui.miUpdates.Add_Click({ Start-FNSUpdateCheck })
$ui.miAbout.Add_Click({ Show-Msg (T 'about.text' @($FNS_Version, $FNS_Links.Repo)) (T 'title.about') | Out-Null })
$ui.txtFilter.Add_TextChanged({ Set-FNSFilter })
$ui.tabs.Add_SelectionChanged({
        param($source, $evtArgs)
        if ($evtArgs.OriginalSource -eq $ui.tabs) { Set-FNSFilter }
    })
$Window.Add_KeyDown({
        param($source, $evtArgs)
        if ($evtArgs.Key -eq 'F1') { try { Start-Process $FNS_Links.Repo } catch { } }
    })
$Window.Add_Closing({
        try { $timer.Stop() } catch { }
        if ($script:Job) { try { $script:Job.PS.Stop() } catch { } }
        try { $script:RS.Close(); $script:RS.Dispose() } catch { }
    })

Update-FirewallPanel
Update-ReservationGrid
$Window.Add_ContentRendered({
        if (-not @($cfg.Firewalls).Count) { Show-Settings }
    })

try { [void]$Window.ShowDialog() }
catch { Write-Host (Format-FNSError $_) -ForegroundColor Red }
