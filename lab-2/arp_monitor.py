#!/usr/bin/env python3
import argparse
import json
import os
import subprocess
import syslog
import time

DEFAULT_STATE = "/var/lib/arp-monitor/state.json"


def read_neighbors(interface):
    output = subprocess.check_output(
        ["ip", "-j", "neigh", "show", "dev", interface],
        text=True,
    )
    neighbors = {}
    for entry in json.loads(output):
        ip = entry.get("dst")
        mac = entry.get("lladdr")
        state = entry.get("state", [])
        if ip and mac and "FAILED" not in state and "INCOMPLETE" not in state:
            neighbors[ip] = mac.lower()
    return neighbors


def load_state(path):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except FileNotFoundError:
        return {}


def save_state(path, neighbors):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(neighbors, handle, indent=2, sort_keys=True)
        handle.write("\n")


def report(level, message):
    syslog.syslog(level, message)
    print(message, flush=True)


def check_once(interface, state_path):
    known = load_state(state_path)
    current = read_neighbors(interface)
    if not known:
        save_state(state_path, current)
        print(f"baseline created: {len(current)} entries")
        return 0

    alerts = 0
    for ip, old_mac in sorted(known.items()):
        new_mac = current.get(ip)
        if new_mac and new_mac != old_mac:
            report(
                syslog.LOG_WARNING,
                f"MAC change detected: ip={ip} old={old_mac} new={new_mac} iface={interface}",
            )
            known[ip] = new_mac
            alerts += 1
    if alerts:
        save_state(state_path, known)
    else:
        print("no MAC changes")
    return 1 if alerts else 0


def main():
    parser = argparse.ArgumentParser(description="Detect ARP MAC changes for known IPv4 neighbors")
    parser.add_argument("--interface", default="enp0s9")
    parser.add_argument("--state", default=DEFAULT_STATE)
    parser.add_argument("--baseline", action="store_true")
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--interval", type=int, default=5)
    args = parser.parse_args()

    syslog.openlog("arp-monitor", syslog.LOG_PID, syslog.LOG_AUTH)

    if args.baseline:
        neighbors = read_neighbors(args.interface)
        save_state(args.state, neighbors)
        print(f"baseline written: {len(neighbors)} entries -> {args.state}")
        return 0

    if args.once:
        return check_once(args.interface, args.state)

    print("watching ARP neighbor table (Ctrl+C to stop)")
    while True:
        check_once(args.interface, args.state)
        time.sleep(args.interval)


if __name__ == "__main__":
    raise SystemExit(main())
