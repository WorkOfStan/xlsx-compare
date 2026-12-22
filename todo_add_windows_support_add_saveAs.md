# TODO: Save As v mininterface

Mininterface už má třídu [`PathTag`](https://github.com/CZ-NIC/mininterface/blob/main/mininterface/tag/path_tag.py), která podporuje následující parametry:

| Parametr   | Význam                        |
| ---------- | ----------------------------- |
| `multiple` | Výběr více souborů            |
| `exist`    | Kontrola existence            |
| `is_dir`   | Výběr a validace adresáře     |
| `is_file`  | Validace existujícího souboru |

Doplnil bych dva nové volitelné parametry:

```python
save_as: bool = False
"""Open a Save As dialog allowing a new or existing file."""

default_extension: Optional[str] = None
"""Default file extension for the Save As dialog."""
```

### Implementace GUI

V [`_tk_interface/utils.py`](https://github.com/CZ-NIC/mininterface/blob/main/mininterface/_tk_interface/utils.py#L71-L120) už existuje funkce `choose_file_handler()`, která rozhoduje, jaký dialog se otevře.

Stačí ji rozšířit o další variantu.

| Konfigurace                 | Tkinter dialog            |
| --------------------------- | ------------------------- |
| `PathTag()`                 | `askopenfilename()`       |
| `PathTag(multiple=True)`    | `askopenfilenames()`      |
| `PathTag(is_dir=True)`      | `askdirectory()`          |
| **`PathTag(save_as=True)`** | **`asksaveasfilename()`** |

Samotný [Tkinter už Save As podporuje](https://docs.python.org/3/library/dialog.html#tkinter.filedialog.asksaveasfilename). Není potřeba přidávat žádnou externí závislost.

Dialog by měl:

- Předvyplnit aktuální název souboru z formuláře.
- Otevřít odpovídající adresář.
- Umožnit zadání nového i výběr existujícího souboru.
- Volitelně doplnit příponu.
- Vyžádat potvrzení při přepsání existujícího souboru.
- Při zrušení zachovat původní hodnotu formuláře.
- Nevytvářet žádný soubor samotným výběrem.

Ošetřil bych také nesmyslné kombinace parametrů, například `save_as=True` společně s `multiple=True` nebo `is_dir=True`.

**Důležité je zachovat zpětnou kompatibilitu.** Existující aplikace by se po aktualizaci knihovny chovaly stejně jako dosud.

## Jak by potom vypadal xlsx-compare?

Pokud bychom navrhli výše uvedené API, změna na straně aplikace by byla minimální.

```python
from typing import Annotated

from mininterface.tag import PathTag
```

```python
@dataclass
class Env:
    """Compare Excel files sheet by sheet."""

    file1: Positional[Path]
    """First Excel file path"""

    file2: Positional[Path]
    """Second Excel file path"""

    output: Annotated[
        Positional[Path],
        PathTag(save_as=True, default_extension=".xlsx"),
    ] = Path("comparison_output.xlsx")
    """Output Excel file path"""
```

Zbytek aplikace by mohl zůstat beze změny. Kombinaci `Annotated` a `Positional` bych ověřil regresním testem proti nové verzi knihovny.

## Odhad náročnosti

Orientační odhad včetně testů a dokumentace:

| Změna                                   | Náročnost  |     Odhad |
| --------------------------------------- | ---------- | --------: |
| Save As v Tkinter GUI                   | Malá       |     1–2 h |
| Save As testy a dokumentace             | Malá       |     1–2 h |
| Integrace do xlsx-compare               | Velmi malá |    30 min |

## Pull request pro [CZ-NIC/mininterface](https://github.com/CZ-NIC/mininterface)

**`feat: support Save As dialogs for PathTag`**
- Rozšíření veřejného API.
- Nativní dialog v Tkinteru.
- Validace, dokumentace a testy.
