#!/bin/sh
set -eu

# Baseline: drop unsolicited inbound traffic, permit established sessions.
iptables -F
iptables -P INPUT DROP
iptables -P FORWARD DROP
iptables -P OUTPUT ACCEPT

iptables -A INPUT -i lo -j ACCEPT
iptables -A INPUT -m conntrack --ctstate ESTABLISHED,RELATED -j ACCEPT

# Management access over the host-only and lab networks.
iptables -A INPUT -i eth1 -p tcp --dport 22 -j ACCEPT
iptables -A INPUT -i eth2 -p tcp --dport 22 -j ACCEPT

# Keep diagnostic ICMP echo available for the lab.
iptables -A INPUT -p icmp --icmp-type echo-request -j ACCEPT

# Log and reject the vulnerable legacy services.
iptables -A INPUT -p tcp --dport 21 -m limit --limit 5/min -j LOG --log-prefix 'FTP-BLOCK: '
iptables -A INPUT -p tcp --dport 21 -j REJECT --reject-with tcp-reset
iptables -A INPUT -p tcp --dport 23 -m limit --limit 5/min -j LOG --log-prefix 'TELNET-BLOCK: '
iptables -A INPUT -p tcp --dport 23 -j REJECT --reject-with tcp-reset
