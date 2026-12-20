#!/usr/bin/env bash
set -euo pipefail

# Pins this machine's current LAN/Wi-Fi IP address so phones can keep using https://<IP>:3000.

case "$(uname -s)" in
  MINGW*|MSYS*|CYGWIN*)
    powershell.exe -NoProfile -ExecutionPolicy Bypass -Command '
      $ErrorActionPreference = "Stop"
      $config = Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq "Up" } | Select-Object -First 1
      if (-not $config) { Write-Host "Khong tim thay mang dang ket noi toi router."; exit 1 }
      $index = $config.InterfaceIndex
      $ip = @($config.IPv4Address)[0].IPAddress
      $prefix = @($config.IPv4Address)[0].PrefixLength
      $gateway = @($config.IPv4DefaultGateway)[0].NextHop
      $dhcp = (Get-NetIPInterface -InterfaceIndex $index -AddressFamily IPv4).Dhcp
      if ($dhcp -eq "Disabled") {
        Write-Host "IP da co dinh tu truoc: $ip"
      } else {
        Set-NetIPInterface -InterfaceIndex $index -AddressFamily IPv4 -Dhcp Disabled
        Remove-NetIPAddress -InterfaceIndex $index -AddressFamily IPv4 -Confirm:$false -ErrorAction SilentlyContinue
        Remove-NetRoute -InterfaceIndex $index -AddressFamily IPv4 -DestinationPrefix "0.0.0.0/0" -Confirm:$false -ErrorAction SilentlyContinue
        New-NetIPAddress -InterfaceIndex $index -AddressFamily IPv4 -IPAddress $ip -PrefixLength $prefix -DefaultGateway $gateway | Out-Null
        Set-DnsClientServerAddress -InterfaceIndex $index -ServerAddresses $gateway
        Write-Host "Da co dinh IP $ip tren $($config.InterfaceAlias)."
      }
      Write-Host "Dien thoai vao bang: https://${ip}:3000"
    '
    echo "Neu sau nay doi sang wifi khac, chay scripts/reset_dhcp_ip.sh."
    ;;
  Linux*)
    if ! command -v nmcli >/dev/null 2>&1; then
      echo "Can nmcli (NetworkManager) de dat IP co dinh tren Linux." >&2
      exit 1
    fi
    CON_NAME="$(nmcli -t -f NAME,TYPE,STATE con show --active | awk -F: '$2 ~ /ethernet|wireless/ {print $1; exit}')"
    if [ -z "$CON_NAME" ]; then
      echo "Khong tim thay ket noi mang dang hoat dong." >&2
      exit 1
    fi
    DEV="$(nmcli -g GENERAL.DEVICES con show "$CON_NAME")"
    IP_CIDR="$(nmcli -g IP4.ADDRESS dev show "$DEV" | head -n1)"
    GW="$(nmcli -g IP4.GATEWAY dev show "$DEV" | head -n1)"
    sudo nmcli con mod "$CON_NAME" ipv4.addresses "$IP_CIDR" ipv4.gateway "$GW" ipv4.dns "$GW" ipv4.method manual
    sudo nmcli con up "$CON_NAME"
    echo "Da co dinh IP ${IP_CIDR%/*} tren '$CON_NAME'."
    echo "Dien thoai vao bang: https://${IP_CIDR%/*}:3000"
    ;;
  *)
    echo "He dieu hanh $(uname -s) chua duoc ho tro tu dong. Hay giu IP tinh tren router." >&2
    exit 1
    ;;
esac
