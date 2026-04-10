# Sistema de Pedidos — Baterías Caden

Aplicación web para gestión y optimización de pedidos mensuales.

---

## Acceso

- **Usuario:** `admin`
- **Contraseña:** `caden2026`

> Cambiá la contraseña en `app.py`, línea: `USERS = {'admin': 'caden2026'}`

---

## Uso mensual (flujo normal)

1. **Fin de mes:** exportá las ventas del mes desde tu sistema de facturación (mismo formato Excel de siempre)
2. Entrá a la app → **Cargar ventas** → subí el archivo
3. Entrá a **Cargar stock** → subí el stock actual (descargá la plantilla desde esa misma pantalla)
4. Entrá a **Generar pedido** → seleccioná el mes siguiente → el sistema calcula todo
5. Hacé clic en **Exportar Excel** → te baja el pedido listo para enviar al proveedor

---

## Instalación local (para probar en tu PC)

### Requisitos
- Python 3.10 o superior
- Windows, Mac o Linux

### Pasos

```bash
# 1. Descomprimí la carpeta baterias_app

# 2. Abrí una terminal en esa carpeta y ejecutá:
pip install -r requirements.txt

# 3. Iniciá la app:
python app.py

# 4. Abrí el navegador en:
http://localhost:5000
```

---

## Deploy en Railway (acceso desde cualquier dispositivo)

Railway es gratuito para uso pequeño como este.

### Paso a paso

1. Creá cuenta en https://railway.app con tu Gmail o GitHub

2. Desde el dashboard de Railway → **New Project** → **Deploy from GitHub**
   - Si no tenés GitHub: usá **Deploy from local** o **Upload folder**

3. Subí la carpeta `baterias_app` completa

4. Railway detecta automáticamente que es Python por el `Procfile`

5. Una vez deployado, te da una URL tipo `https://baterias-caden.up.railway.app`

6. Listo — podés acceder desde cualquier dispositivo con esa URL

### Variables de entorno recomendadas en Railway
```
SECRET_KEY = [elegí una cadena larga aleatoria]
```

---

## Estructura de archivos

```
baterias_app/
├── app.py              ← Lógica principal de la aplicación
├── requirements.txt    ← Dependencias Python
├── Procfile            ← Instrucción de inicio para Railway
├── templates/          ← Pantallas de la app
│   ├── base.html
│   ├── login.html
│   ├── index.html
│   ├── cargar_ventas.html
│   ├── cargar_stock.html
│   ├── pedido.html
│   └── historial.html
└── data/
    └── baterias.db     ← Base de datos (se crea automáticamente)
```

---

## Cómo funciona el cálculo de pedido

```
A pedir = MAX(0,  demanda_proyectada  +  stock_seguridad  +  cobertura_tránsito  −  stock_actual)
```

Donde:
- **Demanda proyectada** = promedio histórico del mes × factor tendencia año en curso × coeficiente estacional
- **Stock seguridad** = 7 días de demanda proyectada
- **Cobertura tránsito** = 7 días (proveedores A y B) o 12 días (proveedor C)
- **Coeficiente estacional** = calculado de tus datos reales 2023-2025

---

## Soporte

Ante cualquier problema, contactar al desarrollador con el mensaje de error que aparece en pantalla.
