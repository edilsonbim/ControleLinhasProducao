# Control de Lineas de Produccion

Aplicacion de escritorio para gestionar empleados, descansos, operadores de carretilla y generacion de turnos de produccion.

## Version

- Version: `1.0.0`
- Build: `20260530.1`
- Autor: `biM`
- GitHub: <https://github.com/edilsonbim>

## Funcionalidades

- Cadastro e edicion de empleados.
- Control de grupos de descanso.
- Calendario visual con dias de descanso por color.
- Generacion de turnos para 5 lineas de produccion.
- Seleccion de operadores de carretilla.
- Reglas de prioridad por sexo y tarea.
- Historico de asignaciones para evitar repeticion excesiva.
- Exportacion de listas en `.docx` listas para imprimir.

## Como ejecutar en desarrollo

```bash
pip install -r requirements.txt
python controle_linhas_visual.py
```

## Como generar el ejecutable

```bash
python -m PyInstaller --onefile --windowed --name ControleLinhasProducaoVisual controle_linhas_visual.py
```

El ejecutable se genera en:

```text
dist/ControleLinhasProducaoVisual.exe
```

## Archivos de datos

La aplicacion usa `funcionarios.xlsx` en la misma carpeta desde donde se ejecuta el programa.

Al generar turnos, crea documentos `.docx` dentro de la carpeta `listas_producao/`.
