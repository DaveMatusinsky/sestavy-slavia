# Sestavy TJ Slavia Kroměříž

Stránka pro sestavy družstev A, B a C: hráči odpovídají Můžu / Nemůžu, vedoucí družstva skládá sestavu 4 + 2 náhradníci, za hráče, který nemůže, automaticky nastoupí náhradník. Aplikace vede statistiky účasti.

## Jak to funguje

- `index.html` – stránka na GitHub Pages (mobil, čeština).
- `Code.gs` – Google Apps Script nad Google tabulkou (listy `hraci`, `zapasy`, `sestavy2`, `auta2`, `historie`).
- Přihlášení: jeden společný odkaz a tři PINy (hráč, vedoucí, správce) ve vlastnosti skriptu `pins`. Po zadání PINu si hráč vybere své jméno. PIN vedoucího platí jen pro vedoucí, PIN správce jen pro správce. Bez platného PINu skript nevrací žádná data; po 15 špatných pokusech se přihlašování na 15 minut zastaví. PINy mění správce v aplikaci.
- Role: hráč, vedoucí družstva, správce. Vedoucí a správci jsou ve vlastnostech skriptu (`captains`, `admins`).
- Zápasy mají stálé ID, takže po přeložení zůstanou odpovědi i sestava; hráč dostane výzvu k potvrzení.
- Uzávěrka odpovědí je 24 hodin před zápasem, pak se automatické střídání zastaví a sestavu mění jen vedoucí.
- Každou hodinu běží `hourly()`: zmrazí sestavy po uzávěrce a pošle vedoucímu e-mail, když v sestavě zůstalo prázdné místo.
- Data ze STISu zapisuje plánovaná úloha přes klíč `syncKey` (operace `setMatches`, `syncPlayers`, `setPlayed`, `syncFail`). Prázdný nebo podezřele krátký rozpis se nikdy nezapíše.
- Vývoj STR: každá aktualizace hráčů uloží snímek STR do listu `str_historie` (datum, hráč, STR); operace `strHistory` doplní starší hodnoty. Graf je v záložce Statistiky → Vývoj STR. Data obnovuje jednou za 14 dní plánovaná úloha přes `syncKey`.

## Změny v nasazení

1. Vlož `Code.gs` do projektu Apps Scriptu, ulož.
2. Jednou spusť `migrate()` (převede starou verzi s PINem) a `installTriggers()`.
3. Implementovat → Spravovat implementace → upravit → Nová verze.
