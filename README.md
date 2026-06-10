# 📋 ระบบแจ้งแก้ไขเอกสาร · ศรีชลธร

ระบบจัดการเอกสารแก้ไขระหว่างฝ่าย **บัญชี ⇄ จัดซื้อ** บริษัท ศรีชลธร จำกัด  
พัฒนาบน Google Apps Script พร้อม LINE Notification

---

## Workflow

```
บัญชีแจ้ง → pending_ack
จัดซื้อรับทราบ → in_progress
บัญชีรับเอกสาร → pending_clear_received
บัญชีเคลียร์ → cleared
```

## LINE Notification

| ขั้นตอน | ประเภท |
|---|---|
| บัญชีแจ้งใหม่ | 1:1 → จัดซื้อ ทันที |
| จัดซื้อรับทราบ | 1:1 → บัญชี ทันที |
| รับเอกสาร / เคลียร์ | รวมส่งกลุ่ม (16:30 หรือกดด้วยตัวเอง) |

## ไฟล์

| ไฟล์ | หน้าที่ |
|---|---|
| `Code.gs` | Backend — Google Apps Script |
| `doc-correction-app.html` | Frontend — Web App UI |
| `appsscript.json` | Apps Script manifest |

## การติดตั้ง

ดู [INSTALL.md](INSTALL.md) หรือดูคำอธิบายใน `Code.gs` บรรทัดแรก
