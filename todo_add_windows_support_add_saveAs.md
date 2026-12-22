Prošel jsem tvůj fork `mininterface` ve verzi **1.4.0**, jeho historii, nainstalovanou verzi 1.2.2 i původní repozitář na GitHubu. Na Windows jsem také reprodukoval dvě konkrétní chyby.

**Obě funkcionality jsou podle mě dobře realizovatelné přímo v `mininterface`.** Save As je poměrně jednoduché rozšíření. Windows kompatibilita vyžaduje hlubší zásah, ale příčina je dobře identifikovatelná.

| Funkcionalita                        | 1.2.2 | 1.3.0 | 1.3.1 | 1.4.0 |
| ------------------------------------ | ----- | ----- | ----- | ----- |
| Dialog Open                          | ✅    | ✅    | ✅    | ✅    |
| Dialog Save As                       | ❌    | ❌    | ❌    | ❌    |
| Spouštění GUI kompatibilní s Windows | ✅    | ❌    | ❌    | ❌    |

## 1. Proč novější mininterface nefunguje na Windows?

### Hlavní problém – komunikace mezi procesy

Od verze 1.3.0 se změnila architektura knihovny. Grafické i terminálové rozhraní se spouští v samostatném procesu, se kterým hlavní aplikace komunikuje prostřednictvím pipes.

V souboru [`subprocess_base.py`, řádky 109–116](https://github.com/CZ-NIC/mininterface/blob/main/mininterface/_lib/subprocess_base.py#L109-L116) je následující kód:

```python
cmd_r, cmd_w = os.pipe()
res_r, res_w = os.pipe()

self._process = subprocess.Popen(
    [sys.executable, "-c",
     self._CHILD_CMD.format(read_fd=cmd_r, write_fd=res_w)],
    pass_fds=(cmd_r, res_w),
)
```

Problém je v parametru `pass_fds`, který Python podporuje pouze na POSIX systémech.

Při přímém spuštění této části tvého forku jsem na Windows dostal přesně tuto chybu:

```text
AssertionError: pass_fds not supported on Windows.
```

To vysvětluje, proč bylo potřeba zůstat u verze 1.2.2.

### Jak bych to opravil

Zachoval bych současnou architekturu včetně samostatných procesů a existujícího komunikačního protokolu.

Pouze bych oddělil způsob předávání komunikačních kanálů podle operačního systému.

```mermaid
flowchart TD
    A[Mininterface] --> B[SubprocessAdaptorBase]
    B --> C{Operační systém}
    C -->|Linux / macOS| D[Stávající pass_fds]
    C -->|Windows| E[STARTUPINFO a handle_list]
    D --> F[Samostatný proces UI]
    E --> F
    F --> G[Tk GUI]
    F --> H[Textual TUI]
```

Na Windows bych použil standardní prostředky Pythonu:

- `msvcrt.get_osfhandle()` pro získání systémových handles.
- `STARTUPINFO.lpAttributeList["handle_list"]` pro předání pouze potřebných handles potomkovi.
- `msvcrt.open_osfhandle()` pro jejich převod zpět na file descriptory v potomkovi.
- Binární režim komunikace a korektní uzavření všech prostředků i při chybě.

Tento postup popisuje přímo dokumentace Pythonu pro [subprocess](https://docs.python.org/3/library/subprocess.html#subprocess.STARTUPINFO.lpAttributeList) a [msvcrt](https://docs.python.org/3/library/msvcrt.html#msvcrt.open_osfhandle).

Výhodou je, že by zůstala zachována současná komunikace pomocí `os.read()` a `os.write()`, serializace, callbacky i obsluha formulářů.

### Druhý problém – textové rozhraní

Zajímavé je, že autor už Windows kompatibilitu částečně řešil.

V historii je commit `040538a` z 18. června 2026:

> feat (text): windows support on TextInterface

V souboru [`_text_interface/adaptor.py`](https://github.com/CZ-NIC/mininterface/blob/main/mininterface/_text_interface/adaptor.py#L4-L9) je připravený fallback:

```python
try:
    from simple_term_menu import TerminalMenu
except ImportError:
    TerminalMenu = None
```

Jenže při mém testu knihovna `simple_term_menu` vyhodila:

```text
NotImplementedError: "Windows" is currently not supported.
```

Proto se připravený fallback vůbec nepoužije.

Oprava je velmi jednoduchá. Ideálně bych na Windows import této nepodporované knihovny rovnou přeskočil a v `pyproject.toml` podmínil její instalaci platformou.

### Třetí problém – CI

Současný [workflow pro testy](https://github.com/CZ-NIC/mininterface/blob/main/.github/workflows/run-unittest.yml) používá pouze:

```yaml
runs-on: ubuntu-latest
```

Doplnil bych Windows job, který ověří především:

- Spuštění samostatného procesu.
- Obousměrnou komunikaci včetně Unicode a větších dat.
- Opakované otevření a zavření dialogu.
- Korektní ukončení procesu.
- Dostupnost textového fallbacku.
- Zachování funkčnosti CLI.

Tím se zabrání opakování stejného problému v dalších verzích.

## 2. Jak náročné by bylo přidat Save As?

Tady je situace výrazně jednodušší.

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

## 3. Jak by potom vypadal xlsx-compare?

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

Mimochodem jsem ověřil, že už současná verze 1.2.2 při validaci `PathTag` akceptuje neexistující cestu. Problém skutečně spočívá ve výběrovém dialogu.

## 4. Odhad náročnosti

Orientační odhad včetně testů a dokumentace:

| Změna                                   | Náročnost  |     Odhad |
| --------------------------------------- | ---------- | --------: |
| Windows fallback pro `simple_term_menu` | Velmi malá | 15–30 min |
| Windows komunikace mezi procesy         | Střední    |     3–6 h |
| Windows CI a regresní testy             | Střední    |     2–4 h |
| Save As v Tkinter GUI                   | Malá       |     1–2 h |
| Save As testy a dokumentace             | Malá       |     1–2 h |
| Integrace do xlsx-compare               | Velmi malá |    30 min |

Jde o předběžný odhad. Kompletní Windows testy mohou odhalit další problémy. Lokálně nainstalované verze `tyro` a `textual` jsou starší, než fork vyžaduje, takže jsem neověřil kompletní běh nové verze aplikace.

## 5. Co bych doporučil

Připravil bych v tvém forku **dva samostatné pull requesty** pro původní [CZ-NIC/mininterface](https://github.com/CZ-NIC/mininterface):

1. **`fix: restore Windows compatibility for subprocess-based interfaces`**
   - Komunikace mezi procesy.
   - Textový fallback.
   - Windows CI.

2. **`feat: support Save As dialogs for PathTag`**
   - Rozšíření veřejného API.
   - Nativní dialog v Tkinteru.
   - Validace, dokumentace a testy.

V [otevřených issues upstreamu](https://github.com/CZ-NIC/mininterface/issues) jsem pro tyto dva problémy nenašel existující požadavek.

Obě změny mají obecné využití i mimo `xlsx-compare`. Investice přímo do knihovny mi proto dává smysl. Po ověření obou změn bych následně odstranil omezení `<=1.2.2` v `xlsx-compare` a přešel na opravenou verzi.

Zatím jsem nic v žádném repozitáři neměnil.
