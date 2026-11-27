# fortiNetScope

**Tutte le reti dei tuoi FortiGate in una finestra: interfacce, VPN IPsec con le route che le usano davvero, sovrapposizioni tra firewall e spazio IPv4 libero da cui prendere la prossima subnet.**

Sola lettura: invia solo richieste `GET` alla REST API di FortiOS con un token read-only.

![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1-5391FE?logo=powershell&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-10%20%7C%2011%20%7C%20Server-0078D6?logo=windows&logoColor=white)
![Licenza: MIT](https://img.shields.io/badge/Licenza-MIT-green.svg)
![Lingue](https://img.shields.io/badge/UI-English%20%7C%20Italiano-blue)

[English](README.md) · **Italiano**

---

## Cosa fa

| Tab | Contenuto |
|---|---|
| PANORAMICA | Per firewall: modello, FortiOS, errori API, reti per tipo, VPN, VPN senza route o policy, conflitti, uso dei pool, /24 libere |
| RETI | Ogni rete e dove si trova: interfacce (IP secondari, VLAN, tunnel), route, selector / route / policy / reti effettive delle VPN, VIP, IP pool, riservate |
| VPN | Una riga per phase1: peer, **reti effettive**, metodo, selector phase2, route sul tunnel, ID delle policy, selector locali, note |
| IP_PUBBLICI | Ogni indirizzo delle reti WAN: IP dell'interfaccia, gateway, VIP (con NAT e policy che li usano), IP pool, liberi. Gli indirizzi pubblici di VIP / IP pool fuori dalle WAN compaiono come *instradato* |
| CONFLITTI | Sovrapposizioni tra firewall diversi, con la destinazione di ciascun lato |
| SPAZIO_LIBERO | Blocchi liberi di ogni pool, aggregati |
| RISERVATE | Reti riservate |
| MAPPA_INDIRIZZI | Albero 10/8, 172.16/12, 192.168/16 → /16 → /24, colorato libero / in parte usato / pieno; per un blocco, le reti che lo occupano e i blocchi liberi |
| TROVA_RETE | Prime subnet libere della dimensione richiesta, dentro un pool o un CIDR, evitando i range dei router domestici; pulsante *Riserva* |

La casella di ricerca filtra il tab corrente. Scrivendo un IP o un CIDR (es. `10.20.5.7`) mostra le righe la cui rete lo contiene; nel tab VPN mostra le VPN che lo raggiungono. Doppio clic su una riga per vederne tutti i campi.

### Reti effettive di una VPN

Molte VPN dichiarano selector larghi (es. `10.0.0.0/8`) ma instradano nel tunnel solo pochi host. Per ogni phase1:

**effettive = selector phase2 ∩ route sul tunnel (static, BGP, OSPF) ∩ destinazioni delle policy accept verso il tunnel**

- una policy con `dstintf` = il tunnel conta con tutte le sue destinazioni; una policy con `dstintf` = una zona conta per un tunnel della zona solo con le destinazioni che si sovrappongono alle route di quel tunnel (o ai suoi selector se non ha route)

- nessuna route sul tunnel → si usano i selector, con una nota
- solo selector `0.0.0.0/0` → si usano le route
- una policy con `all`, FQDN, `dstaddr-negate` o internet-service non restringe
- le route sul tunnel fuori dai selector sono segnalate nelle note

Solo le reti effettive occupano spazio e vengono controllate per i conflitti.

### WAN e VIP

- Una **WAN** è un'interfaccia con IP pubblico e ruolo `wan`, oppure con una static route di default (`0.0.0.0/0`) su di essa.
- VIP e IP pool dentro una rete di interfaccia interna dello stesso firewall non vengono elencati (ovvi e interni). Quelli sulle WAN, o altrove, sì.
- Un VIP è *usato* quando una policy accept lo ha (o ha il suo VIP group) come destinazione; la PANORAMICA conta i VIP non usati da nessuna policy.

### Ruoli

| Ruolo | Significato | Occupa spazio | Controllo conflitti |
|---|---|---|---|
| Authoritative | La rete sta qui: interfacce, reti effettive delle VPN, route verso router interni, VIP extip, IP pool | sì | sì |
| Declared | Selector VPN, route sul tunnel, destinazioni delle policy | no | no |
| Reference | IP mappati dei VIP | sì | no |
| Transit | Route il cui gateway è un IP di interfaccia di un altro firewall configurato | no | no |
| Excluded | Route blackhole | no | no |
| Reserved | Reti riservate | sì | sì (Info quando la rete compare in configurazione) |

## Avvio rapido

1. Su ogni FortiGate crea un utente API in sola lettura (nessun impatto su traffico, sessioni o HA):

```
config system accprofile
    edit "ro-netinventory"
        set sysgrp read
        set netgrp read
        set fwgrp read
        set vpngrp read
    next
end
config system api-user
    edit "netinventory"
        set accprofile "ro-netinventory"
        set vdom "root"
        config trusthost
            edit 1
                set ipv4-trusthost <IP_PC> 255.255.255.255
            next
        end
    next
end
execute api-user generate-key netinventory
```

Rollback: `delete "netinventory"` in `config system api-user`, poi `delete "ro-netinventory"` in `config system accprofile`.

2. Scarica il repository e avvia `Start-fortiNetScope.cmd` (oppure `powershell.exe -STA -File .\fortiNetScope.ps1`).
3. *Firewall e impostazioni*: aggiungi i firewall, incolla i token, salva.
4. *Prova* ogni firewall, poi *Carica dati*.

Facoltativo, per l'export .xlsx: `Install-Module ImportExcel -Scope CurrentUser` (senza il modulo vengono scritti CSV).

## Report pianificato

```powershell
.\fortiNetScope.ps1 -Auto
```

Scrive `fortiNetScope_<yyyy-MM-dd_HHmm>.xlsx` e `fortiNetScope_LATEST.xlsx` in `OutputFolder`, e un log in `logs\`. Exit code 1 in caso di errori. Va eseguito con l'utente Windows che ha salvato i token.

## config.json

Creato accanto allo script al primo avvio (`config.sample.json` è un esempio). Non è nel repository.

| Impostazione | Default | Significato |
|---|---|---|
| `Language` | sistema | `en` o `it` |
| `Firewalls` | | `Name`, `Host`, `Port`, `Vdoms`, `TokenEnc` (DPAPI: leggibile solo dallo stesso utente Windows sullo stesso PC), `SkipCertCheck` |
| `Pools` | RFC1918 | Range analizzati per lo spazio libero |
| `Discouraged` | router domestici, Docker | `CIDR # nota`: esclusi da *Trova rete* |
| `OutputFolder` | `Documenti\fortiNetScope` | Report e log |
| `ReservedFile` | `reserved.json` | Reti riservate (relativo alla cartella dello script, oppure percorso completo, es. una share) |
| `RetentionDays` | 90 | `-Auto` cancella report e log più vecchi (0 = conserva) |
| `CheckUpdatesAtStartup` | `true` | All'avvio la GUI chiede a GitHub l'ultima release in background e avvisa solo se ne esiste una più recente. *Aiuto > Cerca aggiornamenti* risponde sempre. Non usato da `-Auto` |

## Endpoint API (solo GET)

`monitor/system/status`, `cmdb/system/interface`, `cmdb/system/zone`, `cmdb/vpn.ipsec/phase1-interface`, `cmdb/vpn.ipsec/phase2-interface`, `cmdb/firewall/address`, `cmdb/firewall/addrgrp`, `cmdb/router/static`, `cmdb/firewall/policy`, `cmdb/firewall/vip`, `cmdb/firewall/vipgrp`, `cmdb/firewall/ippool`, `monitor/router/ipv4`.

Le risposte API non vengono mai scritte su disco (la phase1 contiene il PSK cifrato).

## Risoluzione problemi

| Sintomo | Causa |
|---|---|
| 401 | Token errato o scaduto, oppure il PC non è nei `trusthost` dell'api-user |
| 403 | Manca un permesso di lettura nell'accprofile |
| 404 | Endpoint non disponibile su quella versione di FortiOS, o VDOM errato |
| Token non decifrabile | config.json salvato da un altro utente Windows o PC: reinserisci il token |

## Limiti noti

- Solo IPv4
- Address FQDN, geography e dynamic non sono traducibili in reti
- Le interfacce in DHCP / PPPoE non hanno l'IP in configurazione
- "Libera" significa non presente sui firewall configurati e non riservata
- L'uso dei VIP guarda solo le firewall policy: con central NAT o NGFW policy-based un VIP può essere usato senza comparire lì
- Le reti WAN più grandi di /22 non vengono espanse indirizzo per indirizzo

## Licenza

MIT
