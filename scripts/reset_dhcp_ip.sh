#!/usr/bin/env bash
set -euo pipefail

# Reverts scripts/set_static_ip.sh and restores automatic DHCP addressing.

case "$(uname -s)" in
  MINGW*|MSYS*|CYGWIN*)
    powershell.exe -NoProfile -ExecutionPolicy Bypass -Command '
      $ErrorActionPreference = "Stop"
      $config = Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq "Up" } | Select-Object -First 1
      if (-not $config) { Write-Host "Khong tim thay mang dang ket noi toi router."; exit 1 }
      $index = $config.InterfaceIndex
      $ip = @($config.IPv4Address)[0].IPAddress
      $dhcp = (Get-NetIPInterface -InterfaceIndex $index -AddressFamily IPv4).Dhcp
      if ($dhcp -eq "Enabled") {
        Write-Host "May dang nhan IP tu dong ($ip), khong can lam gi."
        exit 0
      }
      Remove-NetRoute -InterfaceIndex $index -AddressFamily IPv4 -DestinationPrefix "0.0.0.0/0" -Confirm:$false -ErrorAction SilentlyContinue
      Set-NetIPInterface -InterfaceIndex $index -AddressFamily IPv4 -Dhcp Enabled
      Set-DnsClientServerAddress -InterfaceIndex $index -ResetServerAddresses
      Write-Host "Da tra lai IP tu dong cho $($config.InterfaceAlias)."
    '
    ;;
  Linux*)
    if ! command -v nmcli >/dev/null 2>&1; then
      echo "Can nmcli (NetworkManager) de tra lai DHCP tren Linux." >&2
      exit 1
    fi
    CON_NAME="$(nmcli -t -f NAME,TYPE,STATE con show --active | awk -F: '$2 ~ /ethernet|wireless/ {print $1; exit}')"
    if [ -z "$CON_NAME" ]; then
      echo "Khong tim thay ket noi mang dang hoat dong." >&2
      exit 1
    fi
    sudo nmcli con mod "$CON_NAME" ipv4.method auto ipv4.addresses "" ipv4.gateway "" ipv4.dns ""
    sudo nmcli con up "$CON_NAME"
    echo "Da tra lai IP tu dong (DHCP) cho '$CON_NAME'."
    ;;
  *)
    echo "He dieu hanh $(uname -s) chua duoc ho tro tu dong." >&2
    exit 1
    ;;
esac
