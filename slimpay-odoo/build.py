#!/usr/bin/env python3
"""Construit index.html (page autonome) à partir de src/page.html et src/core.js.

    python3 build.py          reconstruit index.html
    python3 build.py --check  vérifie que index.html est à jour (code de sortie 1 sinon)
"""
import pathlib
import sys

ICI = pathlib.Path(__file__).resolve().parent
MARQUE = '/*CORE*/'


def construire():
    page = (ICI / 'src' / 'page.html').read_text(encoding='utf-8')
    core = (ICI / 'src' / 'core.js').read_text(encoding='utf-8').rstrip('\n')
    if page.count(MARQUE) != 1:
        sys.exit('src/page.html doit contenir exactement une fois ' + MARQUE)
    return page.replace(MARQUE, core)


if __name__ == '__main__':
    html = construire()
    cible = ICI / 'index.html'
    if '--check' in sys.argv:
        a_jour = cible.exists() and cible.read_text(encoding='utf-8') == html
        print('index.html à jour' if a_jour else 'index.html PAS à jour : lancer python3 build.py')
        sys.exit(0 if a_jour else 1)
    cible.write_text(html, encoding='utf-8', newline='\n')
    print('index.html construit (%d caractères)' % len(html))
