![Python Version](https://img.shields.io/badge/Dev_time-1h_16mins-blue?style=for-the-badge)

# Extract to Excel

Herramienta para extraer datos de extractos de movimientos bancarios en PDF a Excel.

- [Uso](#uso)
- [Compatibilidad](#compatibilidad)

## Uso

```bash
python3 -m venv venv
source venv/bin/activate  # En Windows `venv\Scripts\activate`
```

```bash
pip install -r requirements.txt
```

```bash
python main.py [archivo1.pdf] [archivo2.pdf] ...
```

Si no se pasan argumentos, busca archivos PDF en la carpeta `./files`.

## Compatibilidad

| Banco           | Formato Soportado               | Tested |
| --------------- | ------------------------------- | ------ |
| Banco Santander | Extractos de movimientos en PDF | ✅     |

<hr>

<p align="center">Hecho con ❤️ por <a href="https://linkedin.com/in/selmansem">Souhaib EM</a></p>
