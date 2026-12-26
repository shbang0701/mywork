# 인프라 참조 카탈로그(모델 · 파트 · OS · SW). 공개 벤더 스펙 기본값 + 오프라인 가져오기(catalog-ref) + 로컬 추가(catalog-local) 병합.
# 외부 통신을 하지 않는다. 사용자가 내려받은 JSON을 Read-WtJsonFile로 검사한 뒤 infra/catalog-ref에만 저장한다.
# 기본 카탈로그 원본: docs/catalog/*.json (제조사 공식 사양 및 수명주기 기준).

$ErrorActionPreference = 'Stop'
$script:starterCache = $null
$script:starterJson = @'
{"models":[{"id":"m-dell-r540-12lff","category":"서버","vendor":"Dell","modelName":"PowerEdge R540","variant":"12x3.5 LFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":95,"slotPreset":[{"name":"Slot 1 (LOM Mezzanine x8)","minCpu":1},{"name":"Slot 2 (Riser Right FH/LP)","minCpu":1},{"name":"Slot 3 (Riser Left LP)","minCpu":2},{"name":"Slot 4 (System Board LP)","minCpu":2},{"name":"Slot 5 (System Board LP)","minCpu":1},{"name":"Slot 6 (System Board LP)","minCpu":1}],"bayPreset":{"count":12,"form":"3.5 LFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r640-10sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R640","variant":"10x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[{"name":"Slot 1 (R1A LP/HL x16)","minCpu":1},{"name":"Slot 2 (R1A LP/HL x16)","minCpu":1},{"name":"Slot 3 (R2A LP/HL x16)","minCpu":2},{"name":"rNDC (내장 네트워크)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r740-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R740","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (R1B FH/FL x8)","minCpu":1},{"name":"Slot 2 (R1B FH/FL x8)","minCpu":1},{"name":"Slot 3 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 4 (R2A FH/FL x16)","minCpu":2},{"name":"Slot 5 (R2A FH/FL x8)","minCpu":2},{"name":"Slot 6 (R2A LP/HL x8)","minCpu":2},{"name":"Slot 7 (R3A FH/FL x8)","minCpu":2},{"name":"Slot 8 (R3A FH/FL x16)","minCpu":2},{"name":"rNDC (내장 네트워크)","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R750","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[{"name":"Slot 1 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 2 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 3 (R2A LP/HL x16)","minCpu":1},{"name":"Slot 4 (R3B FH/HL x8)","minCpu":2},{"name":"Slot 5 (R3B FH/HL x8)","minCpu":2},{"name":"Slot 6 (R2A LP/HL x16)","minCpu":2},{"name":"Slot 7 (R4B FH/HL x8)","minCpu":2},{"name":"Slot 8 (R4B FH/HL x8)","minCpu":2},{"name":"OCP 3.0 SFF x8","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750xa-8sff","category":"GPU 서버","vendor":"Dell","modelName":"PowerEdge R750xa","variant":"8x2.5 SFF (4xDW GPU)","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":180,"slotPreset":[{"name":"Slot 3 (Rear R2A LP/HL x16)","minCpu":2},{"name":"Slot 4 (Rear R3B FH/HL x8)","minCpu":2},{"name":"Slot 5 (Rear R3B FH/HL x8)","minCpu":2},{"name":"Slot 6 (Rear R2A LP/HL x16)","minCpu":2},{"name":"Slot 31 (Front GPU Left FH/FL x16)","minCpu":2},{"name":"Slot 32 (Front GPU Left FH/FL x16)","minCpu":2},{"name":"Slot 33 (Front GPU Right FH/FL x16)","minCpu":2},{"name":"Slot 34 (Front GPU Right FH/FL x16)","minCpu":2},{"name":"OCP 3.0 x8","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750xs-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R750xs","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (Board LP x16)","minCpu":1},{"name":"Slot 2 (Board LP Gen3 x4)","minCpu":1},{"name":"Slot 3 (Riser LP)","minCpu":2},{"name":"Slot 4 (Riser LP)","minCpu":2},{"name":"Slot 5 (Board LP x16)","minCpu":2},{"name":"Slot 6 (Board LP x16)","minCpu":2},{"name":"OCP 3.0 x16","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r660xs-10sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R660xs","variant":"10x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":90,"slotPreset":[{"name":"Slot 1 (R1a LP/HL x16)","minCpu":1},{"name":"Slot 2 (R2a LP/HL x8)","minCpu":2},{"name":"Slot 3 (R2a LP/HL x8)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r760xs-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R760xs","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[{"name":"Slot 1 (Board Gen4 LP x16)","minCpu":1},{"name":"Slot 2 (Board Gen4 LP x8)","minCpu":1},{"name":"Slot 3 (R1C Gen5 LP x16)","minCpu":2},{"name":"Slot 4 (R1C Gen5 LP x16)","minCpu":2},{"name":"Slot 5 (Board Gen4 LP x16)","minCpu":2},{"name":"Slot 6 (Board Gen4 LP x16)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-xe9780-16e3s","category":"GPU 서버","vendor":"Dell","modelName":"PowerEdge XE9780","variant":"10U Air (16xE3.S NVMe / 8xHGX B200)","sizeU":10,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":12,"psuRedundancy":"6+6","chassisBaseW":800,"slotPreset":[{"name":"Slot 1 (OCP 3.0 SFF Gen5 x8)","minCpu":2},{"name":"Slot 2 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 3 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 4 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 5 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 6 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 7 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 8 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 9 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 10 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 11 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 12 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 13 (Gen5 x16 FH/HL)","minCpu":2}],"bayPreset":{"count":16,"form":"E3.S","iface":"NVMe"},"fixedPorts":["iDRAC10 Front RJ45 x2","iDRAC Direct USB-C","USB-A 2.0","Mini DisplayPort"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl360g9-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL360 Gen9","variant":"8x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":75,"slotPreset":[{"name":"Slot 1 (Primary FH 3/4 x16)","minCpu":1},{"name":"Slot 2 (Primary LP x8)","minCpu":1},{"name":"Slot 3 (Secondary LP x16)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iLO4 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl360g10-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL360 Gen10","variant":"8x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[{"name":"Slot 1 (Primary FH 3/4 x16)","minCpu":1},{"name":"Slot 2 (Primary LP x8)","minCpu":1},{"name":"Slot 3 (Secondary LP x16)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO5 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g10-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen10","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":90,"slotPreset":[{"name":"Slot 1 (Primary FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary FH/FL x8)","minCpu":2},{"name":"Slot 8 (Tertiary FH/FL x8)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iLO5 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g10p-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen10 Plus","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (Primary Gen4 FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary Gen4 FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary Gen4 FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary Gen4 FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary Gen4 FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary Gen4 FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary Gen4 FH/FL x16)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO5 (1G RJ45)","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g11-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen11","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":105,"slotPreset":[{"name":"Slot 1 (Primary Gen5 FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary Gen5 FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary Gen5 FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary Gen5 FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary Gen5 FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary Gen5 FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary Gen5 FH/FL x16)","minCpu":2},{"name":"Slot 8 (Tertiary Gen4 FH/FL x16)","minCpu":2},{"name":"OCP 3.0 Slot 14 (OCP1)","minCpu":1},{"name":"OCP 3.0 Slot 15 (OCP2)","minCpu":2}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO6 (1G RJ45)","USB 3.2 Gen1 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-rx2660-8sff","category":"서버","vendor":"HPE","modelName":"Integrity rx2660","variant":"8x2.5 SFF (Itanium)","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":140,"slotPreset":[{"name":"Slot 1 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 2 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 3 (PCI-X 133/266)","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["iLO2 MP LAN (10/100)","Core LAN 1G x2","RS-232 x2","USB 2.0 x2","VGA"],"refEoS":"2012-06-30","refEoSL":""},{"id":"m-hpe-rx6600-16sff","category":"서버","vendor":"HPE","modelName":"Integrity rx6600","variant":"7U 16x2.5 SFF (Itanium)","sizeU":7,"maxCpu":4,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":350,"slotPreset":[{"name":"Slot 1 (Core I/O PCI-X 66)","minCpu":1},{"name":"Slot 2 (Core I/O PCI-X 66)","minCpu":1},{"name":"Slot 3 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 4 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 5 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 6 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 7 (PCI-X 133/66)","minCpu":1},{"name":"Slot 8 (PCI-X 133/66)","minCpu":1},{"name":"Slot 9 (PCI-X 66 Short)","minCpu":1},{"name":"Slot 10 (PCI-X 66 Short)","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["iLO2 MP LAN (10/100)","Core I/O LAN 1G x2","RS-232 x2","USB 2.0 x2"],"refEoS":"2012-06-30","refEoSL":""},{"id":"m-lenovo-sr630v3-10sff","category":"서버","vendor":"Lenovo","modelName":"ThinkSystem SR630 V3","variant":"10x2.5 SFF AnyBay","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":85,"slotPreset":[{"name":"Slot 1 (Riser 1 LP x16)","minCpu":1},{"name":"Slot 2 (Riser 1 LP/FHHL x16)","minCpu":1},{"name":"Slot 3 (Riser 2 LP/FHHL x16)","minCpu":2},{"name":"Slot 6 (Rear OCP 3.0 SFF x16)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["XCC2 (1G RJ45)","USB 3.2 Gen1 x3","VGA"],"refEoS":"","refEoSL":""},{"id":"m-smci-as4125gs-tnrt2","category":"GPU 서버","vendor":"Supermicro","modelName":"A+ Server AS-4125GS-TNRT2","variant":"4U 24x2.5 SFF (10xDW GPU)","sizeU":4,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":4,"psuRedundancy":"2+2","chassisBaseW":320,"slotPreset":[{"name":"AIOM / OCP 3.0 x16","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #1","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #2","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #3","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #4","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #5","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #6","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #7","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #8","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #9","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #10","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #11","minCpu":2}],"bayPreset":{"count":24,"form":"2.5 SFF","iface":"NVMe/SATA/SAS"},"fixedPorts":["IPMI (1G RJ45)","10GBASE-T RJ45 x2","USB x2","VGA","COM"],"refEoS":"","refEoSL":""},{"id":"m-fujitsu-rx1330m6-10sff","category":"서버","vendor":"Fujitsu","modelName":"PRIMERGY RX1330 M6","variant":"10x2.5 SFF","sizeU":1,"maxCpu":1,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":55,"slotPreset":[{"name":"Slot 1 (PCIe 5.0 x8 LP)","minCpu":1},{"name":"Slot 2 (PCIe 4.0 x4 LP)","minCpu":1},{"name":"Slot 3 (PCIe 5.0 x8 LP)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iRMC S6 (1G RJ45)","LOM 1G x2","USB 3.2 Gen1 x4","VGA"],"refEoS":"","refEoSL":""},{"id":"m-fujitsu-rx1330m6-4lff","category":"서버","vendor":"Fujitsu","modelName":"PRIMERGY RX1330 M6","variant":"4x3.5 LFF","sizeU":1,"maxCpu":1,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":55,"slotPreset":[{"name":"Slot 1 (PCIe 5.0 x8 LP)","minCpu":1},{"name":"Slot 2 (PCIe 4.0 x4 LP)","minCpu":1},{"name":"Slot 3 (PCIe 5.0 x8 LP)","minCpu":1}],"bayPreset":{"count":4,"form":"3.5 LFF","iface":"SAS/SATA"},"fixedPorts":["iRMC S6 (1G RJ45)","LOM 1G x2","USB 3.2 Gen1 x4","Front USB-C","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-powerscale-f600","category":"스토리지","vendor":"Dell","modelName":"PowerScale F600","variant":"1U Node (8x2.5 NVMe)","sizeU":1,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":467,"slotPreset":[{"name":"Client Frontend NIC (25G/100G x2)","minCpu":0},{"name":"Cluster Backend NIC (IB / 40-100GbE x2)","minCpu":0}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"NVMe"},"fixedPorts":["iDRAC (1G RJ45)","1GbE RJ45 x4","Serial Console"],"refEoS":"2025-08-01","refEoSL":""},{"id":"m-dell-powerstore-1000t","category":"스토리지","vendor":"Dell","modelName":"PowerStore 1000T","variant":"2U Base (21 Data NVMe + 2 NVRAM)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":650,"slotPreset":[{"name":"Node A I/O Module 0","minCpu":0},{"name":"Node A I/O Module 1","minCpu":0},{"name":"Node B I/O Module 0","minCpu":0},{"name":"Node B I/O Module 1","minCpu":0}],"bayPreset":{"count":21,"form":"2.5 SFF","iface":"NVMe"},"fixedPorts":["Node A/B 10G/25GbE x4","Node A/B Mgmt 1G","Node A/B Service 1G","Node A/B mini-SAS HD x2"],"refEoS":"2024-02-02","refEoSL":"2029-02-02"},{"id":"m-dell-unity-350f","category":"스토리지","vendor":"Dell","modelName":"Unity 350F","variant":"2U All Flash DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":480,"slotPreset":[{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS SSD"},"fixedPorts":["SP A/B 10GBASE-T x2","SP A/B CNA x2","SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G"],"refEoS":"2020-07-31","refEoSL":"2026-07-31"},{"id":"m-dell-unity-xt380","category":"스토리지","vendor":"Dell","modelName":"Unity XT 380","variant":"2U Hybrid DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":500,"slotPreset":[{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["SP A/B CNA x2","SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G"],"refEoS":"2028-01-28","refEoSL":""},{"id":"m-dell-unity-xt480","category":"스토리지","vendor":"Dell","modelName":"Unity XT 480","variant":"2U Hybrid DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":540,"slotPreset":[{"name":"SP A Mezzanine 4P","minCpu":0},{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B Mezzanine 4P","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G","USB 3.0"],"refEoS":"2028-01-28","refEoSL":""},{"id":"m-dell-unity-dae-25sff","category":"디스크 선반 (DAE)","vendor":"Dell","modelName":"Unity 2U 25-Drive DAE","variant":"25x2.5 SFF","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"dae2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":180,"slotPreset":[],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["LCC A 12G mini-SAS HD x2","LCC B 12G mini-SAS HD x2"],"refEoS":"","refEoSL":""},{"id":"m-dell-unity-dae-15lff","category":"디스크 선반 (DAE)","vendor":"Dell","modelName":"Unity 3U 15-Drive DAE","variant":"15x3.5 LFF","sizeU":3,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"dae2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":140,"slotPreset":[],"bayPreset":{"count":15,"form":"3.5 LFF","iface":"SAS"},"fixedPorts":["LCC A 12G mini-SAS HD x2","LCC B 12G mini-SAS HD x2"],"refEoS":"","refEoSL":""},{"id":"m-ibm-fs5010-24sff","category":"스토리지","vendor":"IBM","modelName":"FlashSystem 5010 (2072-2H4)","variant":"2U 24x2.5 SFF","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":250,"slotPreset":[{"name":"Canister 1 HIC","minCpu":0},{"name":"Canister 2 HIC","minCpu":0}],"bayPreset":{"count":24,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["Canister 1/2 1GbE RJ45 x2","Canister 1/2 12G SAS x1","USB"],"refEoS":"2021-04-10","refEoSL":"2026-12-31"},{"id":"m-quantum-dxi4800","category":"스토리지","vendor":"Quantum","modelName":"DXi4800","variant":"2U Base Node (12x3.5 LFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":300,"slotPreset":[{"name":"Network Slot 1","minCpu":0},{"name":"Network Slot 2","minCpu":0},{"name":"Network Slot 3","minCpu":0},{"name":"Network Slot 4","minCpu":0}],"bayPreset":{"count":12,"form":"3.5 LFF","iface":"NL-SAS"},"fixedPorts":["10GbE x2","1GbE x1","Service 1GbE","iDRAC","Serial","VGA","USB 2.0 x2"],"refEoS":"","refEoSL":""},{"id":"m-dell-s5232f-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S5232F-ON","variant":"32x100G QSFP28 + 2x10G SFP+","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":360,"slotPreset":[],"bayPreset":null,"fixedPorts":["100GbE QSFP28 x32","10GbE SFP+ x2","Rear OOB Mgmt 1G","Rear RS-232 Console","Micro-USB Console"],"refEoS":"2026-06-08","refEoSL":"2031-06-07"},{"id":"m-dell-s5224f-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S5224F-ON","variant":"24x25G SFP28 + 4x100G QSFP28","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":200,"slotPreset":[],"bayPreset":null,"fixedPorts":["25GbE SFP28 x24","100GbE QSFP28 x4","Rear OOB Mgmt 1G","Rear RS-232 Console","Micro-USB Console"],"refEoS":"2026-06-08","refEoSL":"2031-06-07"},{"id":"m-dell-s4148t-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S4148T-ON","variant":"48x10GBASE-T + 2x40G + 4x100G","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":320,"slotPreset":[],"bayPreset":null,"fixedPorts":["10GBASE-T RJ45 x48","40GbE QSFP+ x2","100GbE QSFP28 x4","Rear OOB Mgmt 1G","Console"],"refEoS":"","refEoSL":""},{"id":"m-dell-s3148","category":"네트워크 스위치","vendor":"Dell","modelName":"Networking S3148","variant":"48x1G RJ45 + 2x1G Combo + 2x10G SFP+","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":75,"slotPreset":[],"bayPreset":null,"fixedPorts":["1G RJ45 x48","1G SFP Combo x2","10GbE SFP+ x2","OOB Mgmt 1G","RS-232 Console","Rear Stack 21G x2"],"refEoS":"2023-12-29","refEoSL":"2028-12-28"},{"id":"m-nvidia-sb7800","category":"네트워크 스위치","vendor":"NVIDIA / Mellanox","modelName":"Switch-IB 2 SB7800","variant":"36x100G EDR InfiniBand QSFP28","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":136,"slotPreset":[],"bayPreset":null,"fixedPorts":["EDR IB 100G QSFP28 x36","Rear Mgmt 1G RJ45","Rear RS-232 Console","USB 2.0"],"refEoS":"2023-04-30","refEoSL":""},{"id":"m-cisco-mds9132t","category":"SAN 스위치","vendor":"Cisco","modelName":"MDS 9132T (DS-C9132T-K9)","variant":"16P Fixed + 16P Slot (Max 32P 32G FC)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[],"bayPreset":null,"fixedPorts":["32G FC SFP+ x16 (Base 8)","16P FC Expansion Slot x1","OOB Mgmt 1G x2","RS-232 Console","USB"],"refEoS":"","refEoSL":""},{"id":"m-ibm-san24b-6","category":"SAN 스위치","vendor":"IBM","modelName":"SAN24B-6 (Brocade G610 OEM)","variant":"24P 32G FC (Single Fixed PSU)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":1,"psuRedundancy":"단독","chassisBaseW":63,"slotPreset":[],"bayPreset":null,"fixedPorts":["32G FC SFP+ x24 (Base 8)","Mgmt 1G RJ45","RS-232 Console","USB"],"refEoS":"2022-05-24","refEoSL":""},{"id":"m-brocade-ds6510b","category":"SAN 스위치","vendor":"Dell / Brocade","modelName":"Connectrix DS-6510B (Brocade 6510)","variant":"48P 16G FC (Base 24)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[],"bayPreset":null,"fixedPorts":["16G FC SFP+ x48 (Base 24)","Mgmt 10/100 RJ45","RS-232 Console","USB"],"refEoS":"2020-04-17","refEoSL":"2025-06-17"},{"id":"m-generic-sw-1u","category":"네트워크 스위치","vendor":"범용","modelName":"범용 1U 스위치 (타팀 관리)","variant":"1U","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-pdu-0u","category":"PDU","vendor":"범용","modelName":"범용 0U 수직 PDU","variant":"0U 수직","sizeU":0,"maxCpu":0,"defaultMount":"0U 좌","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-pdu-1u","category":"PDU","vendor":"범용","modelName":"범용 1U 수평 PDU","variant":"1U 수평","sizeU":1,"maxCpu":0,"defaultMount":"후면","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-patch-1u","category":"패치패널","vendor":"범용","modelName":"범용 1U 패치패널","variant":"24P / 48P","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""}],"parts":[{"id":"p-cpu-4214r","cat":"CPU","vendor":"Intel","name":"Xeon Silver 4214R (12C, 2.4GHz)","pn":"","spare":"","powerW":100,"cores":12},{"id":"p-cpu-4314","cat":"CPU","vendor":"Intel","name":"Xeon Silver 4314 (16C, 2.4GHz)","pn":"","spare":"","powerW":135,"cores":16},{"id":"p-cpu-5218","cat":"CPU","vendor":"Intel","name":"Xeon Gold 5218 (16C, 2.3GHz)","pn":"","spare":"","powerW":125,"cores":16},{"id":"p-cpu-6248r","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6248R (24C, 3.0GHz)","pn":"","spare":"","powerW":205,"cores":24},{"id":"p-cpu-6338","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6338 (32C, 2.0GHz)","pn":"","spare":"","powerW":205,"cores":32},{"id":"p-cpu-6430","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6430 (32C, 2.1GHz)","pn":"","spare":"","powerW":270,"cores":32},{"id":"p-cpu-6740e","cat":"CPU","vendor":"Intel","name":"Xeon 6740E (96C, 2.4GHz)","pn":"","spare":"","powerW":250,"cores":96},{"id":"p-cpu-6767p","cat":"CPU","vendor":"Intel","name":"Xeon 6767P (64C, 2.4GHz)","pn":"","spare":"","powerW":350,"cores":64},{"id":"p-cpu-6780e","cat":"CPU","vendor":"Intel","name":"Xeon 6780E (144C, 2.2GHz)","pn":"","spare":"","powerW":330,"cores":144},{"id":"p-cpu-6979p","cat":"CPU","vendor":"Intel","name":"Xeon 6979P (120C, 2.1GHz)","pn":"","spare":"","powerW":500,"cores":120},{"id":"p-cpu-9354","cat":"CPU","vendor":"AMD","name":"EPYC 9354 (32C, 3.25GHz)","pn":"","spare":"","powerW":280,"cores":32},{"id":"p-cpu-9554","cat":"CPU","vendor":"AMD","name":"EPYC 9554 (64C, 3.1GHz)","pn":"","spare":"","powerW":360,"cores":64},{"id":"p-cpu-itanium-9140m","cat":"CPU","vendor":"Intel","name":"Itanium 2 9140M (2C, 1.66GHz)","pn":"","spare":"","powerW":104,"cores":2},{"id":"p-cpu-itanium-9150m","cat":"CPU","vendor":"Intel","name":"Itanium 2 9150M (2C, 1.66GHz)","pn":"","spare":"","powerW":104,"cores":2},{"id":"p-ram-16g-2666","cat":"RAM","vendor":"범용","name":"16GB DDR4-2666 RDIMM","pn":"","spare":"","powerW":5,"capacityGB":16},{"id":"p-ram-32g-3200","cat":"RAM","vendor":"범용","name":"32GB DDR4-3200 RDIMM","pn":"","spare":"","powerW":7,"capacityGB":32},{"id":"p-ram-64g-3200","cat":"RAM","vendor":"범용","name":"64GB DDR4-3200 RDIMM","pn":"","spare":"","powerW":9,"capacityGB":64},{"id":"p-ram-64g-4800","cat":"RAM","vendor":"범용","name":"64GB DDR5-4800 RDIMM","pn":"","spare":"","powerW":8,"capacityGB":64},{"id":"p-ram-128g-4800","cat":"RAM","vendor":"범용","name":"128GB DDR5-4800 RDIMM","pn":"","spare":"","powerW":10,"capacityGB":128},{"id":"p-gpu-a100-80g","cat":"GPU","vendor":"NVIDIA","name":"A100 80GB PCIe","pn":"","spare":"","powerW":300},{"id":"p-gpu-l40s-48g","cat":"GPU","vendor":"NVIDIA","name":"L40S 48GB PCIe","pn":"","spare":"","powerW":350},{"id":"p-gpu-h100-pcie","cat":"GPU","vendor":"NVIDIA","name":"H100 80GB PCIe","pn":"","spare":"","powerW":350},{"id":"p-gpu-h100-sxm5","cat":"GPU","vendor":"NVIDIA","name":"H100 80GB SXM5","pn":"","spare":"","powerW":700},{"id":"p-gpu-h200-sxm","cat":"GPU","vendor":"NVIDIA","name":"H200 141GB SXM","pn":"","spare":"","powerW":700},{"id":"p-gpu-b200-sxm","cat":"GPU","vendor":"NVIDIA","name":"HGX B200 180GB SXM6","pn":"","spare":"","powerW":1000},{"id":"p-nic-bcm57416-2p10g","cat":"NIC","vendor":"Broadcom","name":"BCM57416 2P 10GBASE-T","pn":"BCM957416A4160C","spare":"","powerW":16,"ports":["10GBASE-T x2"]},{"id":"p-nic-x710-2p10g","cat":"NIC","vendor":"Intel","name":"X710-DA2 2P 10GbE SFP+","pn":"","spare":"","powerW":5,"ports":["10G SFP+ x2"]},{"id":"p-nic-e810-2p25g","cat":"NIC","vendor":"Intel","name":"E810-XXVDA2 2P 25GbE SFP28","pn":"","spare":"","powerW":14,"ports":["25G SFP28 x2"]},{"id":"p-nic-cx6-2p100g","cat":"NIC","vendor":"NVIDIA","name":"ConnectX-6 Dx 2P 100GbE QSFP56","pn":"MCX623106AN-CDAT","spare":"","powerW":27,"ports":["100G QSFP56 x2"]},{"id":"p-nic-cx7-1p400g","cat":"NIC","vendor":"NVIDIA","name":"ConnectX-7 1P 400GbE/NDR OSFP","pn":"MCX75310AAS-NEAT","spare":"","powerW":25,"ports":["400G OSFP x1"]},{"id":"p-hba-qle2772-32g","cat":"HBA","vendor":"Marvell / QLogic","name":"QLE2772 2P 32G FC HBA","pn":"R2E09A","spare":"","powerW":13,"ports":["32G FC x2"]},{"id":"p-hba-lpe35002-32g","cat":"HBA","vendor":"Broadcom / Emulex","name":"LPe35002 2P 32G FC HBA","pn":"","spare":"","powerW":12,"ports":["32G FC x2"]},{"id":"p-raid-h740p","cat":"RAID","vendor":"Dell","name":"PERC H740P (8GB Cache)","pn":"","spare":"","powerW":14,"ports":["Internal SAS/SATA"]},{"id":"p-raid-h755","cat":"RAID","vendor":"Dell","name":"PERC H755 Adapter (8GB Cache)","pn":"","spare":"","powerW":14,"ports":["Internal SAS/SATA/NVMe"]},{"id":"p-raid-p408i","cat":"RAID","vendor":"HPE","name":"Smart Array P408i-a SR Gen10 (2GB)","pn":"804331-B21","spare":"","powerW":13,"ports":["Internal SAS/SATA"]},{"id":"p-raid-mr416i","cat":"RAID","vendor":"HPE","name":"MR416i-o Gen11 OCP 3.0 (8GB)","pn":"P47781-B21","spare":"","powerW":14,"ports":["Internal SAS/SATA/NVMe"]},{"id":"p-dsk-480g-sata","cat":"DISK","vendor":"범용","name":"480GB SATA RI SSD (2.5 SFF)","pn":"","spare":"","powerW":3,"capacityGB":480},{"id":"p-dsk-960g-sata","cat":"DISK","vendor":"범용","name":"960GB SATA MU SSD (2.5 SFF)","pn":"","spare":"","powerW":4,"capacityGB":960},{"id":"p-dsk-1.2t-sas10k","cat":"DISK","vendor":"Seagate","name":"1.2TB 10K SAS HDD (2.5 SFF)","pn":"ST1200MM0009","spare":"","powerW":7,"capacityGB":1200},{"id":"p-dsk-3.84t-sata","cat":"DISK","vendor":"Samsung","name":"PM893 3.84TB SATA SSD (2.5 SFF)","pn":"","spare":"","powerW":3,"capacityGB":3840},{"id":"p-dsk-3.84t-nvme","cat":"DISK","vendor":"범용","name":"3.84TB U.2 NVMe SSD (2.5 SFF)","pn":"","spare":"","powerW":14,"capacityGB":3840},{"id":"p-dsk-15.36t-nvme","cat":"DISK","vendor":"Solidigm","name":"D7-P5520 15.36TB U.2 NVMe SSD","pn":"SSDPF2KX153T11Z","spare":"","powerW":20,"capacityGB":15360},{"id":"p-dsk-3.84t-e3s","cat":"DISK","vendor":"범용","name":"3.84TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":14,"capacityGB":3840},{"id":"p-dsk-7.68t-e3s","cat":"DISK","vendor":"범용","name":"7.68TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":16,"capacityGB":7680},{"id":"p-dsk-15.36t-e3s","cat":"DISK","vendor":"범용","name":"15.36TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":20,"capacityGB":15360},{"id":"p-dsk-18t-sas-lff","cat":"DISK","vendor":"Seagate","name":"Exos X18 18TB 7.2K SAS HDD (3.5 LFF)","pn":"ST18000NM004J","spare":"","powerW":10,"capacityGB":18000},{"id":"p-io-unity-fc32-4p","cat":"IO","vendor":"Dell","name":"Unity 4P 32G FC I/O Module","pn":"","spare":"","powerW":18,"ports":["32G FC x4"]},{"id":"p-io-unity-25g-4p","cat":"IO","vendor":"Dell","name":"Unity 4P 25GbE SFP28 I/O Module","pn":"","spare":"","powerW":20,"ports":["25G SFP28 x4"]},{"id":"p-opt-sfpp-10g-sr","cat":"OPTIC","vendor":"Intel","name":"10GBASE-SR SFP+ (E10GSFPSR)","pn":"E10GSFPSR","spare":"","powerW":1},{"id":"p-opt-sfp28-25g-sr","cat":"OPTIC","vendor":"범용","name":"25GBASE-SR SFP28","pn":"","spare":"","powerW":1},{"id":"p-opt-qsfp28-100g-sr4","cat":"OPTIC","vendor":"NVIDIA","name":"100GBASE-SR4 QSFP28 (MMA1B00-C100D)","pn":"MMA1B00-C100D","spare":"","powerW":2},{"id":"p-opt-osfp-400g-dr4","cat":"OPTIC","vendor":"NVIDIA","name":"400G DR4 OSFP (MMS4X00-NS400)","pn":"MMS4X00-NS400","spare":"","powerW":9},{"id":"p-opt-fc32g-sw","cat":"OPTIC","vendor":"범용","name":"32G FC SW SFP+","pn":"","spare":"","powerW":1},{"id":"p-psu-550w","cat":"PSU","vendor":"범용","name":"550W AC PSU","pn":"","spare":"","powerW":0,"ratedW":550},{"id":"p-psu-750w","cat":"PSU","vendor":"범용","name":"750W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":750},{"id":"p-psu-800w","cat":"PSU","vendor":"범용","name":"800W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":800},{"id":"p-psu-1100w","cat":"PSU","vendor":"범용","name":"1100W Platinum/Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":1100},{"id":"p-psu-1400w","cat":"PSU","vendor":"범용","name":"1400W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":1400},{"id":"p-psu-1600w","cat":"PSU","vendor":"범용","name":"1600W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":1600},{"id":"p-psu-2000w","cat":"PSU","vendor":"범용","name":"2000W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2000},{"id":"p-psu-2400w","cat":"PSU","vendor":"범용","name":"2400W Platinum/Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2400},{"id":"p-psu-2800w","cat":"PSU","vendor":"범용","name":"2800W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2800},{"id":"p-psu-3000w","cat":"PSU","vendor":"범용","name":"3000W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":3000},{"id":"p-psu-3200w","cat":"PSU","vendor":"Dell","name":"3200W Titanium PSU (XE9780)","pn":"","spare":"","powerW":0,"ratedW":3200}],"os":[{"id":"os-rhel6","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 6.10","defaultArch":"x86_64","refEoS":"2020-11-30","refEoSL":"2024-06-30"},{"id":"os-rhel7","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 7.9","defaultArch":"x86_64","refEoS":"2024-06-30","refEoSL":"2029-05-31"},{"id":"os-rhel8","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 8.10","defaultArch":"x86_64","refEoS":"2029-05-31","refEoSL":"2033-05-31"},{"id":"os-rhel9","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9 (9.x)","defaultArch":"x86_64","refEoS":"2032-05-31","refEoSL":"2036-05-31"},{"id":"os-rhel94","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.4 (EUS)","defaultArch":"x86_64","refEoS":"2026-04-30","refEoSL":"2028-04-30"},{"id":"os-rhel96","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.6 (EUS)","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2029-05-31"},{"id":"os-rhel98","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.8 (EUS)","defaultArch":"x86_64","refEoS":"2028-05-31","refEoSL":"2030-05-31"},{"id":"os-rocky8","family":"Linux","profile":"rhel","vendor":"Rocky Linux Project","name":"Rocky Linux 8.10","defaultArch":"x86_64","refEoS":"2024-05-31","refEoSL":"2029-05-31"},{"id":"os-rocky9","family":"Linux","profile":"rhel","vendor":"Rocky Linux Project","name":"Rocky Linux 9","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2032-05-31"},{"id":"os-ubuntu2004","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 20.04 LTS","defaultArch":"x86_64","refEoS":"2025-05-31","refEoSL":"2030-05-31"},{"id":"os-ubuntu2204","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 22.04 LTS","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2032-05-31"},{"id":"os-ubuntu2404","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 24.04 LTS","defaultArch":"x86_64","refEoS":"2029-05-31","refEoSL":"2034-05-31"},{"id":"os-sles15","family":"Linux","profile":"suse","vendor":"SUSE","name":"SLES 15 SP7","defaultArch":"x86_64","refEoS":"2031-07-31","refEoSL":"2034-07-31"},{"id":"os-hpux1131","family":"UNIX","profile":"hpux","vendor":"HPE","name":"HP-UX 11i v3 (B.11.31)","defaultArch":"ia64","refEoS":"2025-12-31","refEoSL":"2028-12-31"},{"id":"os-onefs9","family":"Storage","profile":"onefs","vendor":"Dell Technologies","name":"PowerScale OneFS 9.13.1 LTS","defaultArch":"x86_64","refEoS":"2028-04-30","refEoSL":""},{"id":"os-win2012r2","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2012 R2 Standard","defaultArch":"x86_64","refEoS":"2018-10-09","refEoSL":"2023-10-10"},{"id":"os-win2016","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2016 Standard","defaultArch":"x86_64","refEoS":"2022-01-11","refEoSL":"2027-01-12"},{"id":"os-win2019","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2019 Standard","defaultArch":"x86_64","refEoS":"2024-01-09","refEoSL":"2029-01-09"},{"id":"os-win2022","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2022 Standard","defaultArch":"x86_64","refEoS":"2026-10-13","refEoSL":"2031-10-14"},{"id":"os-win2025","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2025 Standard","defaultArch":"x86_64","refEoS":"2029-11-13","refEoSL":"2034-11-14"},{"id":"os-win10-ltsc1809","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows 10 Enterprise LTSC 2019 (1809)","defaultArch":"x86_64","refEoS":"2024-01-09","refEoSL":"2029-01-09"},{"id":"os-win10-20h2","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows 10 20H2","defaultArch":"x86_64","refEoS":"2023-05-09","refEoSL":""},{"id":"os-esxi67","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 6.7","defaultArch":"x86_64","refEoS":"2022-10-15","refEoSL":"2023-11-15"},{"id":"os-esxi70","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 7.0","defaultArch":"x86_64","refEoS":"2025-10-02","refEoSL":"2027-04-02"},{"id":"os-esxi80","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 8.0","defaultArch":"x86_64","refEoS":"2027-10-11","refEoSL":"2029-10-11"},{"id":"os-citrix82","family":"Hypervisor","profile":"rhel","vendor":"Citrix (Cloud Software Group)","name":"Citrix Hypervisor 8.2 LTSR CU1 (8.2.1)","defaultArch":"x86_64","refEoS":"2025-06-25","refEoSL":"2025-06-25"}],"sw":[{"id":"sw-hiware","cat":"보안","vendor":"넷앤드","name":"HIWARE Agent","defaultPort":"","pkgKeys":["hiware","hwsagent","netand"]},{"id":"sw-ontune","cat":"모니터링","vendor":"팀스톤","name":"ontune Agent","defaultPort":"20001","pkgKeys":["ontune","teemstone"]},{"id":"sw-v3","cat":"백신","vendor":"안랩","name":"V3 Net for Linux / Windows","defaultPort":"","pkgKeys":["v3net","ahnlab","V3 Net"]},{"id":"sw-netbackup","cat":"백업","vendor":"Veritas","name":"NetBackup Client","defaultPort":"1556","pkgKeys":["VRTSnbclt","VRTSpbx","netbackup"]},{"id":"sw-httpd","cat":"WEB","vendor":"Apache","name":"Apache HTTP Server","defaultPort":"80, 443","pkgKeys":["httpd","apache2","Apache HTTP Server"]},{"id":"sw-nginx","cat":"WEB","vendor":"F5 / Nginx","name":"Nginx","defaultPort":"80, 443","pkgKeys":["nginx"]},{"id":"sw-webtob","cat":"WEB","vendor":"티맥스소프트","name":"WebtoB","defaultPort":"80, 443","pkgKeys":["webtob"]},{"id":"sw-tomcat","cat":"WAS","vendor":"Apache","name":"Apache Tomcat","defaultPort":"8080","pkgKeys":["tomcat","Apache Tomcat"]},{"id":"sw-jeus","cat":"WAS","vendor":"티맥스소프트","name":"JEUS","defaultPort":"8088","pkgKeys":["jeus"]},{"id":"sw-postgres","cat":"DB","vendor":"PostgreSQL","name":"PostgreSQL","defaultPort":"5432","pkgKeys":["postgresql-server","postgresql","PostgreSQL"]},{"id":"sw-mariadb","cat":"DB","vendor":"MariaDB","name":"MariaDB","defaultPort":"3306","pkgKeys":["mariadb-server","MariaDB-server","MariaDB"]},{"id":"sw-oracle","cat":"DB","vendor":"Oracle","name":"Oracle Database","defaultPort":"1521","pkgKeys":["oracle-database","Oracle Database"]},{"id":"sw-openjdk","cat":"런타임","vendor":"OpenJDK","name":"OpenJDK","defaultPort":"","pkgKeys":["java-1.8.0-openjdk","java-11-openjdk","java-17-openjdk","java-21-openjdk","openjdk-","OpenJDK"]},{"id":"sw-docker","cat":"컨테이너","vendor":"Docker","name":"Docker Engine","defaultPort":"","pkgKeys":["docker-ce","docker.io"]},{"id":"sw-cuda","cat":"GPU","vendor":"NVIDIA","name":"NVIDIA CUDA Toolkit","defaultPort":"","pkgKeys":["cuda-toolkit","cuda-runtime"]},{"id":"sw-nvdriver","cat":"GPU","vendor":"NVIDIA","name":"NVIDIA GPU Driver","defaultPort":"","pkgKeys":["nvidia-driver","nvidia-dkms"]},{"id":"sw-slurm","cat":"HPC","vendor":"SchedMD","name":"Slurm Workload Manager","defaultPort":"6817, 6818","pkgKeys":["slurm","slurmd"]}]}
'@

function Get-WtInfraStarterCatalog {
    if ($null -eq $script:starterCache) {
        $script:starterCache = $script:starterJson | ConvertFrom-Json -DateKind String
    }
    $script:starterCache
}

function Merge-WtInfraCatalogList([object[]]$BaseItems, [object[]]$RefItems, [object[]]$LocalItems) {
    $ordered = [Collections.Generic.List[object]]::new()
    $index = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    foreach ($layer in @(
        @{ Source = 'builtin'; Items = $BaseItems }
        @{ Source = 'ref'; Items = $RefItems }
        @{ Source = 'local'; Items = $LocalItems }
    )) {
        foreach ($entry in @($layer.Items)) {
            if (-not (Test-WtRecordObject $entry)) { continue }
            $eid = [string](Get-WtField $entry 'id')
            if (-not $eid) { continue }
            $copy = Copy-WtItem $entry
            Set-WtField $copy '_source' $layer.Source
            if ($index.ContainsKey($eid)) {
                $ordered[$index[$eid]] = $copy
            } else {
                $index[$eid] = $ordered.Count
                $ordered.Add($copy)
            }
        }
    }
    $ordered.ToArray()
}

function Get-WtInfraCatalogRecord($Store) {
    $empty = [pscustomobject][ordered]@{ models = @(); parts = @(); os = @(); sw = @() }
    if (-not $Store -or $Store.State -ne 'ok' -or -not @($Store.Items).Count) { return $empty }
    $first = $Store.Items[0]
    if (-not (Test-WtRecordObject $first)) { return $empty }
    [pscustomobject][ordered]@{
        models = @((Get-WtField $first 'models'))
        parts = @((Get-WtField $first 'parts'))
        os = @((Get-WtField $first 'os'))
        sw = @((Get-WtField $first 'sw'))
    }
}

function Update-WtInfraCatalogIndex($Catalog) {
    $starter = Get-WtInfraStarterCatalog
    $refDoc = Get-WtInfraCatalogRecord $Catalog.RefStore
    $localDoc = Get-WtInfraCatalogRecord $Catalog.LocalStore
    $Catalog.Models = @(Merge-WtInfraCatalogList $starter.models $refDoc.models $localDoc.models)
    $Catalog.Parts = @(Merge-WtInfraCatalogList $starter.parts $refDoc.parts $localDoc.parts)
    $Catalog.OsList = @(Merge-WtInfraCatalogList $starter.os $refDoc.os $localDoc.os)
    $Catalog.SwList = @(Merge-WtInfraCatalogList $starter.sw $refDoc.sw $localDoc.sw)

    $mMap = @{}; foreach ($m in $Catalog.Models) { $mMap[[string]$m.id] = $m }
    $pMap = @{}; foreach ($p in $Catalog.Parts) { $pMap[[string]$p.id] = $p }
    $oMap = @{}; foreach ($o in $Catalog.OsList) { $oMap[[string]$o.id] = $o }
    $sMap = @{}; foreach ($s in $Catalog.SwList) { $sMap[[string]$s.id] = $s }

    $Catalog.ModelsById = $mMap
    $Catalog.PartsById = $pMap
    $Catalog.OsById = $oMap
    $Catalog.SwById = $sMap
}

function Open-WtInfraCatalog {
    $refStore = Open-WtStore 'infra/catalog-ref' 1
    $localStore = Open-WtStore 'infra/catalog-local' 1
    $errors = [Collections.Generic.List[string]]::new()
    if ($refStore.State -eq 'error') { $errors.Add("catalog-ref: $($refStore.Error)") }
    if ($localStore.State -eq 'error') { $errors.Add("catalog-local: $($localStore.Error)") }

    $catalog = [pscustomobject][ordered]@{
        RefStore = $refStore
        LocalStore = $localStore
        Error = ($errors -join ' / ')
        Models = @()
        Parts = @()
        OsList = @()
        SwList = @()
        ModelsById = @{}
        PartsById = @{}
        OsById = @{}
        SwById = @{}
    }
    Update-WtInfraCatalogIndex $catalog
    $catalog
}

function Resolve-WtInfraImportKind($RawDoc, [string]$RequestedKind) {
    if ($RequestedKind -and $RequestedKind -in 'models', 'parts', 'os', 'sw') { return $RequestedKind }
    $docKind = [string](Get-WtField $RawDoc 'kind')
    if ($docKind -in 'models', 'parts', 'os', 'sw') { return $docKind }
    $arr = if ($RawDoc -is [array]) { $RawDoc }
        elseif ($null -ne (Get-WtField $RawDoc 'items')) { @((Get-WtField $RawDoc 'items')) }
        elseif ((Test-WtRecordObject $RawDoc) -and [string](Get-WtField $RawDoc 'id')) { @($RawDoc) }
        else { @() }
    $sample = @($arr | Where-Object { Test-WtRecordObject $_ })[0]
    if (-not $sample) { return '' }
    if ($null -ne (Get-WtField $sample 'modelName')) { return 'models' }
    if ($null -ne (Get-WtField $sample 'profile')) { return 'os' }
    if ($null -ne (Get-WtField $sample 'pkgKeys')) { return 'sw' }
    if ($null -ne (Get-WtField $sample 'cat')) { return 'parts' }
    ''
}

function Import-WtInfraCatalogFile {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][string]$Path,
        [ValidateSet('', 'models', 'parts', 'os', 'sw')][string]$Kind = ''
    )
    if ($Catalog.RefStore.State -eq 'error') {
        throw "공개 카탈로그 저장소를 읽지 못해 가져올 수 없습니다: $($Catalog.RefStore.Error)"
    }
    $raw = Read-WtJsonFile -Path $Path
    if ($null -eq $raw) { throw 'JSON 파일 내용이 비어 있습니다.' }

    $resolvedKind = Resolve-WtInfraImportKind $raw $Kind
    if (-not $resolvedKind) { throw '카탈로그 종류(models, parts, os, sw)를 판별하지 못했습니다.' }

    $incoming = if ($raw -is [array]) { @($raw) }
        elseif ($null -ne (Get-WtField $raw 'items')) { @((Get-WtField $raw 'items')) }
        elseif ($null -ne (Get-WtField $raw $resolvedKind)) { @((Get-WtField $raw $resolvedKind)) }
        elseif ((Test-WtRecordObject $raw) -and [string](Get-WtField $raw 'id')) { @($raw) }
        else { @() }
    if (-not $incoming.Count) { throw '가져올 항목이 없습니다.' }

    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $clean = [Collections.Generic.List[object]]::new()
    for ($idx = 0; $idx -lt $incoming.Count; $idx++) {
        $row = $incoming[$idx]
        if (-not (Test-WtRecordObject $row)) { throw "$($idx + 1)번째 항목이 올바른 JSON 객체가 아닙니다." }
        $rid = [string](Get-WtField $row 'id')
        if ([string]::IsNullOrWhiteSpace($rid)) { throw "$($idx + 1)번째 항목에 id가 없습니다." }
        if (-not $seen.Add($rid)) { throw "가져올 파일 안에 중복된 id가 있습니다: $rid" }
        $labelField = if ($resolvedKind -eq 'models') { 'modelName' } else { 'name' }
        if ([string]::IsNullOrWhiteSpace([string](Get-WtField $row $labelField))) {
            throw "항목 '$rid'에 $labelField 값이 없습니다."
        }
        $clean.Add((Copy-WtItem $row))
    }

    $currentRef = Get-WtInfraCatalogRecord $Catalog.RefStore
    $mergedMap = [ordered]@{}
    foreach ($old in @($currentRef.$resolvedKind)) {
        $oid = [string](Get-WtField $old 'id')
        if ($oid) { $mergedMap[$oid] = $old }
    }
    $addedCount = 0; $updatedCount = 0
    foreach ($row in $clean) {
        $rid = [string]$row.id
        if ($mergedMap.Contains($rid)) { $updatedCount++ } else { $addedCount++ }
        $mergedMap[$rid] = $row
    }

    Set-WtField $currentRef $resolvedKind @($mergedMap.Values)
    $Catalog.RefStore = Save-WtStore -Store $Catalog.RefStore -Items @($currentRef)
    Update-WtInfraCatalogIndex $Catalog

    [pscustomobject][ordered]@{
        Kind = $resolvedKind
        Added = $addedCount
        Updated = $updatedCount
        Total = $clean.Count
        StoredTotal = $mergedMap.Count
    }
}

function Save-WtInfraLocalCatalogItem {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][ValidateSet('models', 'parts', 'os', 'sw')][string]$Kind,
        [Parameter(Mandatory)]$Item
    )
    if ($Catalog.LocalStore.State -eq 'error') {
        throw "로컬 카탈로그 저장소를 읽지 못해 저장할 수 없습니다: $($Catalog.LocalStore.Error)"
    }
    $copy = Copy-WtItem $Item
    $cid = [string](Get-WtField $copy 'id')
    if ([string]::IsNullOrWhiteSpace($cid)) {
        $prefix = switch ($Kind) { 'models' { 'm-loc-' } 'parts' { 'p-loc-' } 'os' { 'os-loc-' } default { 'sw-loc-' } }
        $cid = $prefix + (New-WtId)
        Set-WtField $copy 'id' $cid
    }
    $labelField = if ($Kind -eq 'models') { 'modelName' } else { 'name' }
    if ([string]::IsNullOrWhiteSpace([string](Get-WtField $copy $labelField))) {
        throw "$labelField 값을 입력하세요."
    }

    $doc = Get-WtInfraCatalogRecord $Catalog.LocalStore
    $list = [Collections.Generic.List[object]]::new()
    $replaced = $false
    foreach ($existing in @($doc.$Kind)) {
        if ([string](Get-WtField $existing 'id') -ceq $cid) {
            $list.Add($copy)
            $replaced = $true
        } else {
            $list.Add($existing)
        }
    }
    if (-not $replaced) { $list.Add($copy) }

    Set-WtField $doc $Kind $list.ToArray()
    $Catalog.LocalStore = Save-WtStore -Store $Catalog.LocalStore -Items @($doc)
    Update-WtInfraCatalogIndex $Catalog
    $cid
}

function Get-WtInfraModelLabel($Model) {
    if (-not $Model) { return '' }
    $parts = [Collections.Generic.List[string]]::new()
    $v = [string](Get-WtField $Model 'vendor')
    $m = [string](Get-WtField $Model 'modelName')
    $var = [string](Get-WtField $Model 'variant')
    if ($v -and $v -ne '범용') { $parts.Add($v) }
    if ($m) { $parts.Add($m) }
    $base = $parts -join ' '
    if ($var) { "$base ($var)" } else { $base }
}

function Get-WtInfraPartLabel($Part) {
    if (-not $Part) { return '' }
    $v = [string](Get-WtField $Part 'vendor')
    $n = [string](Get-WtField $Part 'name')
    if ($v -and $v -ne '범용') { "$v $n" } else { $n }
}

function Find-WtInfraCatalogItems {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][ValidateSet('models', 'parts', 'os', 'sw')][string]$Kind,
        [string]$Query = '',
        [string]$Category = ''
    )
    $source = switch ($Kind) {
        'models' { $Catalog.Models }
        'parts' { $Catalog.Parts }
        'os' { $Catalog.OsList }
        'sw' { $Catalog.SwList }
    }
    $q = $Query.Trim()
    $catFilter = $Category.Trim()
    $out = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($source)) {
        if ($catFilter) {
            $entryCat = switch ($Kind) {
                'models' { [string](Get-WtField $entry 'category') }
                'os' { [string](Get-WtField $entry 'family') }
                default { [string](Get-WtField $entry 'cat') }
            }
            if ($entryCat -cne $catFilter) { continue }
        }
        if ($q) {
            $haystack = switch ($Kind) {
                'models' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'modelName') $(Get-WtField $entry 'variant') $(Get-WtField $entry 'category')" }
                'parts' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'pn') $(Get-WtField $entry 'spare') $(Get-WtField $entry 'cat')" }
                'os' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'family') $(Get-WtField $entry 'profile')" }
                'sw' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'cat') $(@((Get-WtField $entry 'pkgKeys')) -join ' ')" }
            }
            if ($haystack.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $out.Add($entry)
    }
    $out.ToArray()
}

Export-ModuleMember -Function Get-WtInfraStarterCatalog, Open-WtInfraCatalog, Import-WtInfraCatalogFile, Save-WtInfraLocalCatalogItem,
    Get-WtInfraModelLabel, Get-WtInfraPartLabel, Find-WtInfraCatalogItems
