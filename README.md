# automation-templates

Шаблоны решений для автоматизации на синтетических данных. Показывают подход и архитектуру, без клиентского кода, реальных правил и данных.

## Шаблоны

- **[act-calc-core](act-calc-core)**: расчётное ядро по Excel-актам: разбор, правила в JSON-конфиге, сверка с контрольным отчётом, тесты (Python, pandas, pytest). В работе.

## Как запустить

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Дальше инструкция запуска лежит в README каждого шаблона.
