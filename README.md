# 📋 Paquete Profesional de Hoja de Vida

Combina tu Hoja de Vida con todas tus certificaciones en un solo PDF profesional listo para enviar por correo o WhatsApp.

---

## 🚀 Instalación

```bash
pip install -r requirements.txt
```

Para convertir archivos `.docx` instala **LibreOffice**: https://www.libreoffice.org/

---

## ▶️ Uso

```bash
python app_hv.py
```

### Pasos en la aplicación:
1. Completa tus **datos personales** (nombre, título, teléfono, correo)
2. Selecciona tu **Hoja de Vida** (`.docx` o `.pdf`)
3. Agrega tus **certificaciones** en el orden que desees (`.pdf`, `.jpg`, `.png`, `.docx`)
4. Reordena con ⬆ ⬇ o elimina archivos individuales
5. Haz clic en **🚀 GENERAR PAQUETE PDF**

---

## 📦 Estructura del PDF generado

```
Paquete_HV.pdf
├── 📋 Portada profesional (nombre, título, contacto)
├── 📄 Hoja de Vida
├── ─────────────────────────────────
│   CERTIFICACIONES Y SOPORTES
├── 📄 Certificación 1
├── 📄 Certificación 2
└── 📄 Certificación N...
```

---

## ✅ Formatos soportados

| Formato | HV | Certificaciones |
|---------|:--:|:---------------:|
| `.pdf`  | ✅ | ✅ |
| `.docx` | ✅ | ✅ |
| `.jpg`  | ❌ | ✅ |
| `.png`  | ❌ | ✅ |
| `.bmp`  | ❌ | ✅ |

---

## 📁 Estructura del proyecto

```
paquete_hv/
├── app_hv.py         ← Aplicación principal
├── requirements.txt  ← Dependencias
└── README.md         ← Este archivo
```
