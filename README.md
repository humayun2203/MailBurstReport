# Exchange Mail Burst Detection (PowerShell)

Detect repeated email burst patterns in Exchange Message Tracking Logs based on **Sender + Subject** combinations.

This script helps identify abnormal or repeated mail activity in a defined time window.

---

## 🚀 Features

- Detects repeated email patterns (mail bursts)
- Groups messages by **Sender + normalized Subject**
- Removes common prefixes (RE:, FW:, FWD:)
- Filters results based on a configurable threshold
- Supports exclusion of specific sender domains
- Exports results to CSV for easy analysis

---

## 📌 Use Cases

- Detect duplicate notifications from applications  
- Identify noisy or misconfigured systems  
- Spot potential mail loops early  
- Analyze repeated alert or system messages  
- Support troubleshooting in Exchange environments  

---

## ⚙️ How It Works

The script:

1. Reads Exchange Message Tracking Logs  
2. Normalizes message subjects (removes RE:, FW:, etc.)  
3. Groups messages by **Sender + Subject**  
4. Filters results above a defined threshold  
5. Exports results to a CSV report  

---

## 🧪 Requirements

- PowerShell 5.1+  
- Exchange Management Shell (or Exchange cmdlets available)  
- Permissions to run:

```powershell
Get-MessageTrackingLog
