# Sestavy TJ Slavia Kroměříž

Stránka pro víkendové sestavy A (divize) a B (KS I. tř.) ve stolním tenise. Hráči si odkliknou, jestli můžou, a stránka sama navrhne sestavy podle soupisek, STR a rozpisu zápasů. Výsledek jde jedním tlačítkem zkopírovat do WhatsAppu.

**Odkaz pro tým:** https://davematusinsky.github.io/sestavy-slavia/

## Jak to funguje
- Stránka běží na GitHub Pages (`index.html`).
- Data (soupiska, STR, přezdívky, kdo může) jsou v Google tabulce „Sestavy Slavia“ na účtu david.matusinsky1@gmail.com, list `hraci`.
- Tabulku obsluhuje Apps Script projekt „Sestavy Slavia“ (`Code.gs`), nasazený jako webová aplikace s přístupem „Kdokoli“.

## Údržba
- **STR a přezdívky** jdou upravit přímo na stránce v sekci Soupiska, nebo rovnou v tabulce.
- **Rozpis zápasů** je v `index.html` v poli `M`. Nový zápas se přidá řádkem `['A','2027-03-20','17:00','Soupeř',1]` (1 = doma, 0 = venku).
- Když se změní `Code.gs`, je potřeba v Apps Scriptu dát **Implementovat → Spravovat implementace → upravit (tužka) → Verze: Nová verze → Implementovat**. Adresa webové aplikace zůstane stejná.
- Odkaz může upravovat kdokoli, kdo ho má, tak ho posílej jen do týmové skupiny.
