#!/usr/bin/env python3
"""
Stundenplan-Generator: Erstellt individuelle Stundenpläne pro Klasse und pro Lehrer.

Verwendung:
    python generate_timetables.py <eingabe.xlsx> <ausgabe.xlsx>

Beispiel:
    python generate_timetables.py stundenplan.xlsx stundenplan_output.xlsx
"""

import os
import re
import sys
import argparse
import base64
from io import BytesIO

# Prüfe ob benötigte Pakete installiert sind
_missing_packages = []

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image
except ImportError:
    _missing_packages.append('openpyxl')

try:
    from PIL import Image as PILImage  # Wird von openpyxl für Bilder benötigt
except ImportError:
    _missing_packages.append('pillow')

if _missing_packages:
    print("=" * 50, file=sys.stderr)
    print("FEHLER: Fehlende Python-Pakete!", file=sys.stderr)
    print("=" * 50, file=sys.stderr)
    print(f"\nFolgende Pakete müssen installiert werden:", file=sys.stderr)
    for pkg in _missing_packages:
        print(f"  - {pkg}", file=sys.stderr)
    print(f"\nInstalliere mit:", file=sys.stderr)
    print(f"  pip3 install {' '.join(_missing_packages)}", file=sys.stderr)
    print(f"\nOder:", file=sys.stderr)
    print(f"  pip3 install openpyxl pillow", file=sys.stderr)
    print("=" * 50, file=sys.stderr)
    sys.exit(1)

from collections import defaultdict

# Tkinter für Dateiauswahl (nur wenn ohne Argumente)
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    TKINTER_AVAILABLE = True
except ImportError:
    TKINTER_AVAILABLE = False

# Base64-kodiertes Logo (hier den Base64-String einfügen)
LOGO_BASE64 = """
iVBORw0KGgoAAAANSUhEUgAAAZ8AAABjCAYAAABExQ1CAAAACXBIWXMAAAsTAAALEwEAmpwYAAAABGdBTUEAAK/INwWK6QAAABl0RVh0U29mdHdhcmUAQWRvYmUgSW1hZ2VSZWFkeXHJZTwAACzfSURBVHja7H09jBzJlWZQoPaEXQhd3HXOEToJYWwW11jIYxKQIY9F5yCP1ZAWAsZhtrVYi9WWIIvVzgCLW4HZ3nmT7Q/AbE84Y5ltDwbKvnHWGU0WhD3Mrg6Yi5f9oupV1IvIiPypymbHAxJdXZU/kS8i3vf+4sUDEWhN//yvf/tC/snkMf3tr/90HTgSKFCgQMPQw3sONt/LP0sJNKf41RT/ThCI5nDI31dhqAQKFChQf/SDwIIaYHQq5ZHIY0YAKVCgQIECBfDphTK0co7pl9LSuSGfr8IwCRQoUKAAPn1Sin9n+DfSfi/UBwlQT+RxFIZMoECBAgXw6UoALhUDOooqBJ5jPDcJQyZQoECBAvh0InSvLYnlk+EBFBPLR8V9yqZ7fvb+x0/kESykQIECBbLQnc12e/q7T16DZfLhn768kJ9B2E/lZ+/4jASgM2nZFPj5Uv65JECjgAgAqpC/XzQAz1u0juC6lwhCcG316fM/n4bhFihQoEB3HHxQqANdoMBfSBBKJACdt7mZBKD3+BFcbZB+/Ri/h5TrSJCsOAkq4IabSEDR1wKpcybkf/VdAJ9AgQIF+gjAB0BiIgGHZqqB++ycARYAEHCdlQbrBX6L6X3kNSmCGvyWa9flAEgShKYKgOTnZwR0UvybECsqUKBAgQIh3YmYjwSYz+XxrQY0GQGOjLnmCV53jOcsABQkqLwxWFEVY8WUCErU6nkiNgkKE8bqySUgXWjnzcNQCxQoUKA7Bj4o5CcIIDvg8+GfvgTroxDbC0JneMQQ1yFWyEIC0Ft6c6hgII9HYhOvoc+N6bofAjilBJkrBKQjsUlaSLS/uTqPANhrOMLwCxQoUACfcVOClslcWjLgQhMScC4JyCgwom44ZcmUCDDnYhO7SSQA/RGsIHl8rqwhOEceLwVZ3yM2sSWdSg3oJgg01xgTUtbOQgOez/Gey5AVFyhQoAA+Iya0bJQwTzG7rbYqwNrR3HGRZqEUxMK5wdjNHM9bIHCANfTOACyZQxNj7dwFZ/WgtaPAspC/hZpxgQIFCuAzcgC6RLCZiF3XVoS/UYsnxut2BDwC0EL7eg4AhFbQjJyrp29X2l/1fPg/06yehADPO2JF5WI7wSFQoECBAviMmGYouCGt+hgtogms78E1PjF+J3SrhyFTksGi4foJARBBLJ1YWjI3+HuF/6tMuDfUcpPfPw9WT6BAge4zPbiLjZbA84wAw0xsXG2ZAh95DiQVwCLUM9N9oF4bsaY4SjBWtEUSTGArhokLgMhzX4lN6jUAz0kYdoECBQrgc0cJEw9M8RgFKHPNEuIACOJH4B6LEcQUkMHanucMmBwTMKnwOTTTDp69BGDCc0s8by6/uwxDLlCgQIHu9iLTyPJbTP5awQc3ijvDg1Y0SA2XLMVuvCbWPicSeBTYPAjDLFCgQIG26c4WFsUyOmnX+5z+8u9faWB0iSnXJpfaxOG2cE4WUqkDBQoU6CMDHwSgE3k8QGtjKsxrcmyUSwB60ZPFRSmkUgcKFCiQgUbrEnr6u0/ei407aylB5lT7HawKyHS70b6HRZwqVRpiPhcO1g+sv0nf/q9/s4IFWjJ6hlyOFlhMgAm+WwbwCRQoUCCeBov5YG2zubjN8Lp2OB8EO8RJuKrUiQSVGRH0QAtxu8AU/s/IdgqzFlZKivdrqjw91/6fkSSCizCcAgUKFMiNhnS7AQhAFlnuGPuAzLUlVocGl9pzsalCsMDf5whAOVoaasFpLkHoDVpL3oQWTyEtoGcO70RpGoZQoECBAo3I8kGwSBAgwLJ42XB+rH+BLrX1Oh20crhsM2UJtSYJQBcSfMBlZ9uQbmqx3FT17ClaRE/D8AoUKFAgngaN+aDrLUMLZmnbzRMXbtYgpFeB1gkXkCYOTYj0mJCNMPMtkkB01tBGSkuxux9QDb7yPV4SPkzEZmsHVQUhDTucBgoUKIBPd6ABtxRsNXBBvgdXVo7/GqsCYLVnuH7qEiOSAPQKBXlkOCVH150XSQD6AO2QAHTDtPFb4ZZq7UNO7xuoP5J9/ITpx0r2eeiHu92HRVPSkOV+R4xnI4yJAalPt9sMwQCENFgBC6h1BlaM/D9BCwEOU3mZUtymJzt1NmaxXWClgylaEhkBo6Lle6h2cm7CXOzGfVwIrkvFZusF9V0ZgGdvwgqUlbmwFHSV56h+gXGUcQqIPOd7h8cVOJ7VfVaWZ1LlbD1e5DXPG97njdh1NS84q93S5oXJym9oXyyvu3I4rxNvDACRiI07nztH3Tt1AQ4cF4kwuNRxTGRce4fuuw73d76OGxvyvAeec8u17wcDn6XY7JcDxwxAB6wgyGCTnythr+QMv08hOcEnRRmrXdOyNTeejHuBGtMNMh5iP0tgqD7BcAC6gk+Fgzoj7xMy4vYPOi/I2HShWGx2r20bt1vH/mAcyDaAYDkfIXsS2baUA9kBifIG+geUsqQJhNDSyR08D5ECKHlNYuI73i9zHBdqY0qY04/CrOqHest2AwGLRTMnONnrRAMJJu/xdwChE3DPGbLfIjI4+zLLXa2SDLQR1KwUkKbkf/WOF/heSkAVBtCBCTXFdw5rfQ4HPG89BAynTPVB9XzAtoyNJqJjok4PBCBf2uYrzkMX4OHmtsnaKVqMiyzMqpGBDwLK9/L4IwrdUwQR6PwYtxRQcaHa7MbsMHX9MbEo5j29W+wCQKhxxfj8HK9JiQbFgewVHk/xPAVG8O6PAGRxe4XBCAqiyuNZGMJW10bS8nLw9fdtpSYOqfwHEf4jaNeEzD2Wd22Ah3O74TPaKhZpmFnjs3wqPEAQ5wg2EM94jmBSoLWTkcE2Q+ABt0hJBtecApODEIatsF8xoALm9sIDgOZisyndBNsKAuO4weK7IWC0HuxQgUEerwcCnifIs1x+fh2G8Y6AeWbR6Evs6wn4ttWBysMSf/cVMrHYdtflFi1/jLQc6L6FxhvKYw6AMt3bYOFbSvtQbFz+WQNQpAYggz6bamNiRu5TMm74QO7zYufoJeYDAlgChkojVokHUNkZOm6B2wu80szcicU0hkF05mG2L1EoQ6Za9ttf/+mMaEwwoOMmnzJoSXAeTpicDFJT8oGLljSTAJQ3bevgCTzHmguiCGN8h0zAA/GNE0P/g2CB49QgAG1jhwol+KzWjOnxwWik/JqCK2oAa69iBPYVxMBwXs0Z/iTM3Of4thUnwrjVBfL+2JAsopKTnMaF/K6OJ2N7J2Fa+VETWPcZ87nBmE9EJn9CwCVirCVh6FSfSQrnFmQrhLU1gAMwQ5P+yIFZ10orJoJj1tItUaedk83tjrtaQuhmK5SbAiaSvs03gNN9dsehpRob3DAnjpOmjzjd0qAJjoE4hW/pC7odhNIK+4JrR9K1jywJFJwFVTaNC7hfSLnun3ovr4MxkTOIfRAriDvvXIGW2C3WGTGC9wjdTTuEAlhpU4k2yFTyQ+Y4qC/EbpB6Z0Lgbqos4Rqk9XVYBBVAY4mf21o8yhpLYaM7eVxr/HkrNu64t/d0TM9G7PKqRsIjbgv5iWgfI+vTQp0wyl7FKBnvehobiwADHwH4YOLBEwIwl6TwZqSfa9ESS841QCycLU0JQSkSm3U4c01DggEWewzYuTbgZ1QrRODJsdKCsGi4OfmrdlZtq1Xn+I4APCca6LxBcEtGKOj2TZx1ke05ndgEdmNxkVYGoFk0xTgHcMuUDn3IWUiQKPHB1SthOa/vDLYaPG2HGK/7da/U2zofTBIo8HMhNovJciyXozM8wfM47SPjrBspZJWAvSTWQIzPUdl1cK8SkhDkNRfKmkG/LQzYvMm3DYBF/NJUa7rQhAi0hSuPA++6AKCRAPUO2wbCqJD/Q0bgEjfDc7F4VOWI+t1hszvy22uxKdejhErtZlTvfg9pckihjwkuiTAHyUfBI5wT3OJKaOPzPbalZGTDhLFOZgaFFFzq9bxviDFw46LsycW606YALY0Lshe9gQ8mHSxxkER0UMvvc6bzTW6QjFhLnEYELqVn6GqLxGYBmHLxqdXIE7G9qDPF35cIQE2acKoJ9ljdD0HFtuC0XmEtz1HbSqh2qbUFpSPw0Bp2OvC8IzysJx+N/2AGYKJ4pMeG7pnlkzNacKOAcF3p7Vr1YICAfhcBeSm2Y7Jr/hkWWA9FOdNnU60frhEolza5gCCUGOIzUwPwBToQ9ep2g/U98niM8R5VbDPGQe6q9Rm1VNzaukAAeo8CNSdgkePvXDWFlGhACwfBs9IssCkDnhWW91mTigWhe22Kz12KTRxpjlUZbKADrrT3mmtkie41HeRijP9cKdDBrL8Unz8RIVPn0FSKEaZZI8BkI7bQaFvPHXgIc77ARaSBRk6DbanA1CyD/8/RPTcXm3U1Vi3Voq3EqN2rshfrtTnUQiCD90YOSmWtzLHkyY0m9CnQ6ZrRFvig9VPg/ejz6irX8jd4vxhq0JFdWa07qwLoIOCYwHEBbYRUci3u8wz5OdOABtqfcvz4iKkaGdimwqF8zAEpYSz4CBbpNtV964kmhj7kAOhCudgagAiqk4gRWZqB9gk+mjWgYhOLT5/XsQ4Y1Ge4wHRGBGXZtJ0CAsyCWB8UwJYNgjYnz5tJoX1OgEYHAvHdF9tWmMEdMZfvVw943E01ImCV4B5EEQLRFWa7TcnOq+p5T4i1YiMAIEixfonX6dtLlHgfAJ2bezimC4Mb51Bux+WIgUcpZQtG4YEF1ss9NGHq4/1AhfGEtHluASDqXufuGQ3wPm0Li3501OS2frindqSo4SxwO+wZWA4Y23HSytFPX/721/92LQWusmBiImgShyB7JjZ+Yxi0TUF/LgX8itHa1ASgKd/qe0gueIwgvC6OKD+v9xpiFo7qz9e/B+B8K9/3FK9T5+X3KLbTRcBxAJV3uH9M/i6YsT/2jQWXjCKnFlinAz87tng3hAMIqSr03H1mZI5z1hRYeEdjVg4cwbrNOQenwbbRhlgIuJtwzctECtozHCB14U2IjbRY8zJFS+Wlpu2Dln/uOGDVIJx+90V0pKwcSpwlZNCUIm2gC8xiy8nvM1xg+l5sMgBn2iZ3S4P7IRabVd8V4y6Btl6iG+4sAI8RRGbaOIBFjlf06KjhqfucMRr2FDXdrgJ5SA11ZdDE50MKMktsJvdo+zVaGlkDH03W1GzEY5kDTBeXsrMr86MEH8IE0JxKKXw/IAi9JAMMUo/fgHD2RX0Em3py0PiHo1um7SSPLPeaGDS3BU4M6HyI+TylCQcklXpn4sMiUkiywHfd0UD1Sgaq2Cg5XmHtuxf3CHw4IQRrL/ZVA49zA9lqDBYGwdxUk7BXoYnxEU7oD+IewvVEnFuvaLkma2kTwgiwHK+TsQ5kU1UFLBPkOzZGV4ZrEPBBa6eOeUhB+0Bssr5U/GdGhPkCwcllRX6sWSgXdJX/AcCHTlbIfHsrj52aXgg4Lw3JBpHhWSUjBFKOH5DdJo/vEeBycqQK/O5LyR2csJzbZrmP6s34fE4Qplz5GhSKpaMwpRbDtIvFYKBFS03bF3hUqvukqQ24MPOdQ99FDtp+yim0LovPASz3VX7IATQWlnaa6teNDnyGivlMxaa0jHrxVJtUJQ5ApSlCcL5C95xJGPfhjqh6dG9QXzlXniQTDemh4DaTwJAzbZlDYoG4dSmuMM38BM9VGX40trRAvkcG3pX3yPpZGARNjpuXpahhrwzbMffx/JnWF6rwLrcoOWUECqy3eS82VaBLsdmEjdPWyz7ch8ifeV+eDwIaKu1/JsyuvAyLeXLW5JzsUprh+94gIMwMYJ0b+Lyz5lDeJ8J7FHhfVTVlStoMc3Tfru2UeTcAzA+qvQ5jozLw1aYcNIJiQ6ysarrfIOAjAQQm2Cm605RA1AXxHLO/aKmPyDIxYEBUKuMMQQ2eJehnX5CE+I6K+TCxnogBVfqekG4di03pm60B/Y//8O+3ls77H0PqeZOZnGoWk+IVrO+ZqSw+TKq40AAMtO2XItDahSTHydygXMwVb3GL5CGev8JFkboLEDLIMgYkVE3CCWPZuipIfbmPFHD2AchNq/2pUlQ5gF4kNttoN/VfpfMf+2UuzPGheMhx0QF8EoMsSjtYtDZysaBNQAxguKBgh0rNC3yPeFC3GxHOKsBf4mBWwjtD4HmhCdyFA1OMk1GBUAsXQA1A9EAgijgXxGcSTOAg75jobbSt52Gsn5Ww15gCt9kfA6x4AcBzujeLtk8LXQC9wCPv0zrEyZe5uN/IhoZtg8Kpj2bb0O4bMdz+PgpwgN+RfNZj7Cc4XvacdZZwsSPkU3qHxvGKeDrajo19beEOz3rKjUX4DhNDkkEtH4zrLLUBpzQWqHl2zZxTaBlgrBDGgXvmAzg0m+27L9wQHNf5RLb7foYWDSQQQOq0tHTW7f/Uk2dg0chnJhaXxH0tFDrEhKZxQtX3Z6iMHHlaHE3WSKxZERHnfiP7Sfls+12hltm3cOFSr7tS7SbmFq4ufvWz48Xv/3DT43MS2wJT2EIBF6sufS082Valweer//ivfF/jtcXYEDg2zvY0reotSyR/uAXvObY9lf18Dh4s+DxUzKfACVaXutEWVN5wLiyb1bMGmA+3LwCZS7n483kDAJL/vmlyDTj/piwenbaARwKS6bwGUgVEuQkRSuS4CYc3DsCR65/lpLgimqZt/VnuITRu0P2mu5Om3IZnCIqPMaFgbnkPFUNNHa2FnLE+rNo2tjvxUIQqC28UINwA0IhNLcaY9Bu9x5L0xxXGYxJisZp4kiPA3Tj0zQVWPJkLe0q5KpJcu0tlO1Udv/iv/9vD5f/9z/+XM+e7WH++fULHxkyYsx0LJegdswbbAmiltX0uefPWMGbWXgZ5zlz2LfA+enAoIYGp11PVcAAoTL9UgckK0XRFgST+8ON3auDmT29L+HBxH3oNfKesn+++iPTVxRC4fLxrIdVrgPRJVnzymy+fUpDhAEkHHz3eo37j4kBYYofb5bE2az3Tyu8b8DwT3TK+SiLEsh618daEltiUjNWbO9o3tnFt8nKAoFo18KTqa6M3lD+RidfM+FrI9p2NZGxUh9zwzgI8HNUAdBDwwW0GZsJSZBMHgjL9QShkADYSfI7FJlAJAHRDwUcHIwpIt660iCttMaEaJJ73Suz6hlMJPic28IHvyKCoB8ZfPfrP6vh//J+S0VBWpkQErHqgtL2ITAoY/DOMEwXqF3yMFgYnBAN5uarSFtZ7Lvn+fMTj66DgM/J5V6ICYbJW44f7bCRWNMiwMRPbxmqodSg/PAzehQSeGK8vURgX8ruZ+N0nTumPkERw+suI+wmKlF5q2W5zVxP1y3+pK1nHt+6UTVIFmr7XEpxeM9fW2TjytwXu5qq3Fb47JWD0CkETngP7FUH7intav81EEwY8dOt16iEEp6itL+UES1HYBH77CSZbHTNlZapisHp6egzXBwE//m7WlXTZZydkDBwTIFqfs1fLB6oZYEMXlvU8TWbxggEGGMCptIIudMtHT782FPVb/ujn5VrQS6uHQ3Iwax+BlSPBRq0toL5Xldq5lNbRNbWE5DV/FOZAYR00VtuKNxFuILck185CWR2joItV7MBwvlrjo6zLWNhjgNUajIIl5NIfnPdACauUA3J5jZ6IVMnzHo1Uw7eOr3vSx8oTtbZ4JE8eM+cdic1+ZjX9YM9tLdoCT40wT/98I48TsVk3tB4EMJilFfQtxIQcyk/sWD46GDHnwAr5Ywk878SmcvRMbPZqgdTREwZ4ngh7hkpdwFGe96083uCWEzbr7Vxsgpr1NhLoogvkO3F+/4drEB6QgSOPU3k8JRp4augrEJwFCqJAdmBPmfk/BUvGZEFCX2jXTdBtF2icNGuwglS/7tQP3Cv4QHwHgAcFcpvr6wNB6KXYzX+fIBBkBIhcngVFRo/R6nnNaL+VIMkR+Jz6M65VuFAxIwAcdcj3PBLuC7yUYCvldU3lPmICvhMx7uKIdw2QVvK4RLeB6hOuunmOllYgnpYM8ICl4BIUXzQoh4HGQ7qstK5XpP/sPeEA4x9LsXFTJVJQe7swlFtNAsx6mwLL6aXYlIc3bdamfm+6l1D3kVaOsd0IPl327Vhix6r000Lf6wgLhtbvE1xv/m43j/uqTf64KgRb/u1AvCsGLZ6Vxz2oq3oUiQfB7cby5D1RDgr0HtjOV1lx1cMDtDcVmxx/sCJiKaRLosUrCwM6ecnsiLpFmAEXN4BGhMJ8Kcz59HOxuyCQPU+CTmP1ArR6uNTDgjwnEvxOkhUBw3VcSd6zEiSP/9Pnf3LeDylQN2tI/jnDpINU08RhfYMIAGR3xbSIkZVimM3eAg1HlcNcqkuvwed9x3zAIoD04ucofGPi1oiJCRchGOS42+kO0UQCXO8TC7cqAKYBPRHNe5c4AQ8xR9mqvciDG7RkuEVpGf6uylHkpI2xAtGm+FCg3kHoBjXwVB8XGCgPxINP1uIeYVH13aDWCsIPDtViFMBX8riQx0thLucO6chv0ZJYEwT/pcXzWh5v5KG2McgHbPLSc0/4qeP3uUHrU3w6J2A9I7+5gGWgYUDohBmvSwyyB9oel7mv1YNuzqmPRh3o7oHPwxG9RCo26a76C6mdPM8wgYDbNnfIoDuUDz9tWTKnCXymBl7sgLXAsi+yHc/wu5BifTgAAjecstBpvz2913y5BQ5qtbTZR2bmoKAFuuM0GPjYyssYqN6TnVQNeKGZ6wWpa5SLTdJCqaocoEWktKa56G9fksRiwZne3zTpCnIOu5ujWnSKyRl1KjZNygigMxpKNGVpCmtboHRIR+Gtrwqv64v1ucAVnzMjCp+yMDJ8VttSLVymaFfwyXp87ydiN7ZbtLHQRsh71+cfM0p+vu/kib1YPp9Z9rNBd1qKgyGV/2coaHdWqwPICG0vG0Uq+y0X9bXAxKv4w49z0b18et5yk67KwUyNbOAkNgUPE8kXeI9Fm8zAQINZPysolKhp5gtujGolZhJcz6ILhIVNYZLnwHMWXYQEZmwlFk/BDM+rsL3LjqCXe7bvWGtbL6CLC14XNjdRH/w9JO/lde9w/NQxdB3EkAfGyvn43EzsqZLH3mM+ADZg1eCCSlp+O0aG55iiTK0NtgRN46i/rXiw6NjkpeN7bR2YpVcyp9Lv4obJOhebvZAS5E2IK4wLgK60PosMC1BpmvZCm/RvxWYNmY1icbu+6D0KaS+hLo/Psa0uLmo15grPZIqucUidB52UR7AyMB04Fc3xidb8dWhDW96/acG7rbV/YO0RHkwbnlvLnH2sYRvM8tErO6MbLRbbizRh7cq5/I2WV59qDMrlOXVFBK5idRPBfhanv/z7WctJUTZt0mWKA+H3KRE0KsV6Ra4pGatnQXhYl1EnYAzvUMj/l8EKGhcGMUrDlUXpmBD3S95ibMYomKA6cGOqfYfCnqqtkEwxRYtt5XC+iwfA5I5KtGtbg08P/E26uFB74v0CeT/3dAtOOz4fnqvk8ky4hTDA7fzBwO+dtVq9WT5U66cAhPQazbkEBexc/vZYHpeoyZvKmVScpuC6XTY5r+0Ww3lHtuSaSa0PnoxMzhqcAFAg1iOP7xF0BIJvTFxy8D5lsILaEWyTzB0drZ9Sd59YwEfFHjjBWIpNAdkJUdhyRjBlTRo6uloyRviUOI4i2f4HcIjtVP6K0aqzFrzxiV/o23dnJoHb1IcW4IF3mJF3jiz8TZF/XVx9Nt5PHXnvmsm7Ve3F8vxcbFz6tudO8XqV4MUdOs9MQB/rHoHeKhxwFgBJHlAAA5bOJfmuZoz87hFef4RMUXuWA0hZNQ+bFURBSg7M98K/TMeMWj4tst3UimgYbI8N5yjeZGpBLcbBKuJ2SBCUnmimc45p2IGEvcJBG3CRfc8KPY6O/uav9P1M4tV//JfaEI1rW8UIhYW85sz0bIMWu36Ofp2hsGeFzzk3PYcI7wWjuKXy2hP9OsUXyYet95TnPnDlMaM1RzT24NOHTH8ItB4uTP0pr3lmcM/N5Htc4u+5/j33Ti68N/HCl/eEf1TGlcx7lMiDK8P7K8tzwQBaH+uuItn+m8HdbkpYY50z2Fbgmnz/jGhRM/w/RSF8ji9cumR1uVpBjGvEye3WkQXq+tKS8Qd8ucZY2BGuf1qha03tgjkF1yTyMRabbSkKEajRytkTZTr4KNcbtqGwuKcqFGRXDVbEJaZ3q/7PTWMALSuuvtqMCgBoGwt0txbHqbxPoQnRuRRS8PzLPvtH3vNY7K4Pags8z5qAh7sf8F9eO2UsphS/51xblz68h3dqepcG3hcoIxsFPfP82Oa6k+9fV/KQz8iJxaS8VUuLi5KO48Lwf07HXa/gY9rVkwCQ+l9pRiVxTyjr4BqthVR0DFzqkwq34+W0ARtd6+/oaf1EjDlsczlAVluMAKTWFdFYzxwtx2DtjIxQcOmCyeQS2ZnA8non9xQKj+cOwli3kAp8zsrzvS7wvagQBHdU1HNqcsy0v60CsdD/bwIeKoDl+8YaAE3Edvy2Fe99+WXgPcRifDc39Ho+Wkb6NhbPDUrO9/Q5ss3OsqmXmI8e7zFtG41uo4XYLqejgCcmA6dsqunWUutddr0nrVrNWTPabwvS+S5ANaUaGwCQ2M5ggWoPn8P6INhtlW77HahfMrk2HCa58HRTJK7A4+l+1CsEGIGnSbiDEBTb8Z6JaB9HdQWfVmt7pLB+ot2rpJvRuQAZ8inWFIZYOATd0e2o837WFqg9ec95dpRVPbrkpEFSrTkQwu9KsQmmzgmiw//AnFdiU+/NiUxCWAkPbbD5uN1yl8FqAiOM28TEqnFx29SyQ177itz/QpsIdfDxJz/9y5F6/0DtAUYdPVFlEabsGDP5/zsAD1fQtg/hM9fer2/woR6JylVYM/2XNFhBTvfD588YHtiAh+V9D2tmdniP/ew0JHR311ioF7ebyR1FQQg/1z5FMigqAjzKMqnaaj1KEGvbYa9dcLCltfxcOWqlXQNsU597YTynFJsK3BfktyuM9eRiUw0b7h8qHfRk0dDvfd08JFBcmECHccsNIcDVPel4S5tiSXSONLijlkSYT1yqOfgkbRgsSKd7kz6INRBzcrcZ4l5X8n6ZcC/dtcP7PhascrzHNjWlgRd9Kzd9eg96s3xMbigLvYQsN7EdV1loYOQNPPSzQaC4BumnbYURZ9VAVp7D+qT14KLWjwInsdmCYf71Vz+84oA2uOPaTwbf8xosnyZKByqjoq+TcQY4xziS8LTuXKwVb6vRkA2o7xqc9dDfSUvee1tdDaSHDFwAcTHm+di7280WD9HPo3+RzjUwchKqugDuQ6tqIhuQML9lLtehiy1XE51uJwHvLgFnJY9zeVzAO9P31vkTAGj0VPZ9Q6kdvxKO62RaauA3mkBvFIAe240XPtcZgNJnV003n9Wtyyxrwfu0zxI16DbNGgC66qAMtaXW8rRX8OEWmVpqurV6BidUbYKWsX58OuSYG+wKQBosGbXp2+x//u//vja9HVLD51Tb0beS0ME2WDr9Wj0dycdVO8R2GLOumq+D9ZPT9+1Shkbrk2zHMmyIazCLgyOTYOzovVi24P2y78XMDrw/xNKL1gDXW6q1VkqHtXK6ABAIXF3I2oQu/KaENAzylp0Og7mV9iIBZyWB5qUOUOp/EwhBDTsorio2VW9n8l0uTMBj41egvZPPHjRDbJbmXJCzw5woGuZIKwEIGX+4hoVuKAk1xubcQk4DYEaM1dJZKcHYTynsyzSoJVL2ncHoyPtRUdP46nWdT0OdM697NVk/exKuMKB2AoYAHC715Xxq0GmkKjxEVNtpAh7b7wGMvLR7L2uJ3K/rPjatCRdWmrRkb/5Y3r1gAPeqJ1fPXOymq2e4qDVxyNqKemoHR/oiYp33E4sVNxT4sPLprlCvbjfXeE9b0oXrHgRq7AswTZZN029AX3/1wxt5PJXHI/jcZOnQ+E9ww43G8ikP+Gwn8GnjimRStpssuMjH+hG7acXKoiulkH+H6cxtBHUf4OP6jvkQHTzGtTpdaNCq1n1YQU0WUBNIMW6G2OMRcC4M9pWv9UNBiJ5nAx4X0FCg6+p+C1bPwSyPQh9/i1/9bMgmcMUrO1mHPcXJIp+TcVW/KiszZSyjmfy90RXXN6HrzfUdyzAjDgg+Juvg0+dfWoGoq9XkIGh9A73rfHrThLRZOzrwmM71sVao1fexxn3ke0Ha7ES+w11xKxi3fj5EsoNrGrct9tNTTKiNhn8t2/UU9xFaaO+mXHFzXP1vBIQeAZT2aaPy2sT7PdYbPCjtbZ2PDxApAaxXB7ABj8oUsQlUB2H7QvgHeudd3xmARreA6Oc2brImF9xHADzzOwQ8OvhUAwWc+1SqBqE+XUO422sk+Kw9KPb5oqvF5QkEucVDEmgslo/ukjIJX4+q1FsCtmVAvc2KchhY4FJxEoScO45zz7V574/NujEAD9TGmsn3erpPjayLNoouNyrsMv3ee7J+WvPD9f2xdpqPpTPtIvhxndIZVhpIxW616brAKd5ryzLBStl9ZoOVh+wnfJ/RtKcr7c3yMYGN48p/q9B1EcBycL7ooKEs+uKDsoJcrJ4mK4ZLPTcdd8HakccHsdlSvVca2NWhj4+06/P37ZrxAMfIUwBOfN/PUOrmWuxuI6IX2axMwNcT+JcH7pNpAB8Pq4cDGxdLyRWAHIHnSHTbCx4G/QuX9zZZOTro9Cy4GwFmrAAk2wUVut+hUAHBBu62QbJ6hhDoaPVQsCxdaql1EYqG99hXanfMgIJOeV/9QBdnOhT71J8762tc4DkmYb/1XI+in115f6drOw6ecOADKnDuQAI6Fd0X9aXY+b368jkXog4Yeir1x0AAOmKzWd4EtdZYvuegsRIqaDostFTAwyk1iyHa6kCVJgCf+QonR35QgZ71/R42MIb7wFofyfeUgE4Ewh5iTbhQlRYOhrae9DUu8Nkutxuq6O8W7/via9v+Yu4Z+9xvEPBRANIEPK6LNemAUP5zLpWZAy55/mvhXpW2yX2QyvvF8vkrl/b/4z/8++0H3FCvi2WjwIez9O5S3Ee+ywsUHDNNcA4OPANYQkvNDZWrKsoHyGgqGEHVqwBsim25aOsDvSsV9hkBpq3K267KRou+yw/A+3zM81yvOM7xdNCYT9NCyw4VAHysrBg7Ku+hw2CQl5KRz1SauOkdfSw4F/C4qxYPxnJey+NzeXyPwmFvwEP37Olz7x5Y8Ch2MyGTNppmT21q5XLybItu1WUuVtgAfVM0KARbbaZusIESP4o+eN/QH668H2p8ec03l+8HsXxsoPKLv/sGBsL0F//6t9KS+GZKhHptKv/CKmTLek/wf/45nPNN3eny/Ao/1/9/0BaEyhd+SQX3d19EO3JE7AbyJoLP0lFa3OLLf/lk+dn7Ly/BolFAurZ0JH3qyTOb++0uAY3Y7DUUO2i9MGnn+7Z4mlw7LYFn3mWLhC4uQHyflbb3TOSy346n5k3707aVc2ESwGTfnSfymKjFm/KvrxLIErrectLWCAX3aR+8NjxzhSWA9sZ71w3i9p1l2bSQGvpZ8X7QmI8EmmMiiKYUZDrQzMNC0LXB/Ec/L/VJQrU0+FF16iUDVGef/Ia3aLaAx1Ln7mMgjNdE2K8R+exDmRgwucB1MtBJ0TRZsYpwyrxrygkaXyFn2H3XR7ik2vxYAiD5rr3R291XbItUeXijrpf/g6VyqvcT7Q+GH9MGSyvRrBHY+bOgfdQGgBqqVCw53nfd0gKtNp336YjEQeU7HxUAPehZKB2JTaqsEkx3nQqGwbmD26O+9ic//ctKj/dw24y7utf2Ed+RbXhGtMaIWIIT0X0xI/ById+j9x0W5cB+owlFGIOtfe9KAJKtqRNGeQLgOXFs3/d0vMjrnjddowvIJk1WPuOD1kf17qpdhKC853vG6jnx6AdoD7UK9fvpv+/0Abn3Ew1YYLfSR0wb3orddX1zmzXSxGscB9WWS+/3fziz8KkP3n+ugdqa93p70UKicigeOiOO6esHrnPrYQ+C6hiZM8j6jBGQzf3WSF9/9cMdQPn6q1tAMwBN3sDvSvil1caW95pY/h+CcrR29lUGvuo4sY7RvZYYeLOUk+h0yBdo4TZJtDE0rYHuVz/zFoIobHOxu1WE72LtCTMOYk2Th/9XfVkB0C+4pfbWolT53RRBY+XDa3ndCweLQ7e4uvI+0/i0xXsGHO+MUIW2tgYfKQRfEdAJ1B3QvIHtDlGJ1s7Fnp/bJgbzDPtnbumnCrXoy9FN6tsYSiK2A+91ogx+7+QKgpgF3kMHjpnD9WXD70sN0Kd4DXx3wblpDO2phN39FzPgWaf3o7uvcbdR3FF1IRxruo2A92MZh42g6AU+zNqMQIGaLA+YRMuhYzsGeqO5QCqiiU81IeXqUgTtNxmzEICaaKjhzzXrI63dVL/6WY78yBmlaIoKJTe/545unCbwUYtFc6Z9S/y+WLuObt+Fa49VGMNvaP3oADRBQIFMOMWHioyRCI+Z8HQzj4D3owIe9T8HQE7ggzGAxNPKUR2ZM5O/aCOMIKPsF3/3zROxW+V2arAcPkYr4s5YOqDpHQh01uO+x3uleL8bqpGPWACcoGDVU48nLTwWFQr6q57aBn/AQpuJ3QXgLu2rXIUxgtNTJjahC/17wftDApIOQA8dQKfJ5KwIksPfsil1tm0mWF2iRohrlcodf1jfh7o/zvTrfvTzUmVnUUCiAfRgxfVj5dTFHw9YjXqI3SvVsWLcI10AqNrDhD9HTXvZQRHztvTQ9ZfjM+HZV6w75vd/uEQrIfVoX47Ac+PJCyhOqhSIeUuFKhGO62sOxfu7RA8MoHNsGRDKmqkP3zUafe3hwwBQJyIApY4ATm4TMsNxcPD4BwlIt4lDFvg+a0VKTXqXtQuO7aPZUPO+1oE4PvsJCs9YNGehqn5d+gp5G79sfML2zcVmWYbeHuiTtA8LABNJaFbupEkBgb7C9/qWnL+V7XZo3uN7FWJTrmrapv86PLMx85OOjQca6ByhZpAwEzNHrbbTgkBfq8cETHQha18A1ABOyt0XaxZULO4HlUQIFAg4o9LIGKF31OBSqXwWhtpAyAWAEBxBwJaHTFbAdpj4UvSwNqU1QJvuMaSL08CPnbGBbXqB8lG5/lYj473K0EyHBp6u/fSAAI9KJZwQxAdBkw2RGusDQmMBICDTItOvv/oh59rT41GRGN/ap1yzagsNbKp9VyA4pNAbSrO/T3TXwGds4+su97UPPx6itZOikMyIG2VQrda08NIGVPSaeoHVh/0yGvLqP/sN386f/PQvANAKpK9c311tFz1gs+8MeNyZCWfI3hl7EsIh+dUHuAf6uOj/CzAAmdXQZu+GDrwAAAAASUVORK5CYII=
"""

DAYS = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag']
HOURS = [1, 2, 3, 4, 5, 6]
TIMES = ['07:15 - 08:00', '08:15 - 09:00', '09:25 - 10:10',
         '10:15 - 11:00', '11:35 - 12:20', '12:25 - 13:10']

COLORS = {
    'stunde': 'EF857D',
    'montag': 'F8D786',
    'dienstag': 'FFFD8B',
    'mittwoch': 'AAF8A0',
    'donnerstag': '8DD4FB',
    'freitag': 'CC87F8'
}
DAY_COLORS = [COLORS['montag'], COLORS['dienstag'], COLORS['mittwoch'],
              COLORS['donnerstag'], COLORS['freitag']]

# Styles (global für Wiederverwendung)
TITLE_FONT = Font(name='Arial Black', size=20, color="000000")
SUBTITLE_FONT = Font(name='Arial Black', size=15, color="000000")
HEADER_FONT = Font(name='Arial', size=13, color="000000")
CELL_FONT = Font(name='Arial', size=13, color="000000")
TIME_FONT = Font(name='Arial', size=11, color="000000")

BORDER_FULL = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
BORDER_TOP = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'))
BORDER_BOTTOM = Border(left=Side(style='thin'), right=Side(style='thin'), bottom=Side(style='thin'))

CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
BOTTOM = Alignment(horizontal='center', vertical='bottom', wrap_text=True)
TOP = Alignment(horizontal='center', vertical='top', wrap_text=True)
WHITE_FILL = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type="solid")


def get_cell_color(cell):
    """Extrahiert die Hintergrundfarbe einer Zelle als Hex-String."""
    if cell.fill and cell.fill.fgColor:
        color = cell.fill.fgColor
        if color.type == 'rgb' and color.rgb and color.rgb != '00000000':
            return color.rgb
        elif color.type == 'theme':
            return f"THEME_{color.theme}"
    return None


def parse_teacher_colors(ws):
    """Liest Lehrer-Farb-Zuordnung aus Spalte 1 nach 'Lehrer'."""
    teacher_map = {}
    found_lehrer = False

    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row=row, column=1)
        value = cell.value

        if value and str(value).strip().lower() == 'lehrer':
            found_lehrer = True
            continue

        if found_lehrer and value:
            color = get_cell_color(cell)
            if color:
                teacher_map[color] = str(value).strip()

    return teacher_map


def color_to_teacher(color, teacher_map):
    """Gibt Lehrernamen für Farbe zurück."""
    if not color or color == 'NONE':
        return ''
    return teacher_map.get(color, '')


def is_class_name(text):
    """Prüft ob Text ein gültiger Klassenname ist."""
    if not text:
        return False
    text = str(text).strip()
    pattern = r'^\d+[a-zA-Z]?(\s*/\s*\d+)?(\s*\+\s*\d+[a-zA-Z]?(\s*/\s*\d+)?)*$'
    return bool(re.match(pattern, text))


def split_class_names(class_string):
    """Spaltet Klassennamen in [(klasse, gruppe), ...] auf."""
    if not class_string:
        return []

    result = []
    for part in re.split(r'\s*\+\s*', str(class_string).strip()):
        part = part.strip()
        if not part:
            continue
        if '/' in part:
            class_part, group_part = part.split('/', 1)
            result.append((class_part.strip(), group_part.strip()))
        else:
            result.append((part, None))
    return result


def get_merged_cell_height(ws, row, col):
    """Gibt Höhe einer verbundenen Zelle zurück."""
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row and merged.min_col <= col <= merged.max_col:
            return merged.max_row - merged.min_row + 1
    return 1


def parse_stundenplan_sheet(ws, teacher_map):
    """Parst Stundenplan-Sheet und gibt Klassen- und Lehrerdaten zurück."""
    classes_data = defaultdict(list)
    teachers_data = defaultdict(list)
    current_day = None

    for row in range(1, ws.max_row + 1):
        day_cell = ws.cell(row=row, column=1)
        if day_cell.value in DAYS:
            current_day = day_cell.value

        hour_cell = ws.cell(row=row, column=2)
        if not hour_cell.value or not current_day:
            continue

        try:
            hour = int(hour_cell.value)
        except (ValueError, TypeError):
            continue

        col = 3
        while col <= ws.max_column:
            class_cell = ws.cell(row=row, column=col)
            class_name = str(class_cell.value) if isinstance(class_cell.value, int) else class_cell.value

            if is_class_name(class_name):
                color = get_cell_color(class_cell)
                subject_col = col + 1
                subject = ws.cell(row=row, column=subject_col).value or ""
                merged_height = get_merged_cell_height(ws, row, subject_col)
                teacher = color_to_teacher(color, teacher_map)

                for hour_offset in range(merged_height):
                    for class_only, group in split_class_names(class_name):
                        entry = {
                            'day': current_day,
                            'hour': hour + hour_offset,
                            'subject': subject,
                            'color': color or "NONE",
                            'group': group,
                            'teacher': teacher,
                            'class': class_only
                        }
                        classes_data[class_only].append(entry)

                        if teacher:
                            teachers_data[teacher].append(entry)
            col += 1

    return clean_class_data(classes_data), teachers_data


def clean_class_data(classes_data):
    """Fügt Daten von Basisklassen zu Varianten hinzu."""
    all_classes = set(classes_data.keys())
    base_classes = [c for c in all_classes if c.isdigit()]

    for base in base_classes:
        variants = [c for c in all_classes if c.startswith(base) and len(c) > len(base) and c[len(base)].isalpha()]
        if variants:
            for variant in variants:
                classes_data[variant].extend(classes_data[base])
            del classes_data[base]

    return classes_data


def get_sorted_keys(data_dict, is_class=True):
    """Gibt sortierte Liste der Keys zurück."""
    if is_class:
        return sorted(data_dict.keys(), key=lambda x: (int(''.join(filter(str.isdigit, x)) or '0'), ''.join(filter(str.isalpha, x))))
    return sorted(data_dict.keys())


def create_timetable(ws, start_row, name, schedule_data, secondary_field, teacher_map=None):
    """
    Erstellt Stundenplan-Tabelle.
    secondary_field: 'teacher' für Klassenpläne, 'class' für Lehrerpläne
    """
    row = start_row

    # Logo aus Base64
    if LOGO_BASE64.strip():
        try:
            logo_data = base64.b64decode(LOGO_BASE64.strip())
            logo_stream = BytesIO(logo_data)
            img = Image(logo_stream)
            aspect = img.width / img.height
            img.height = 50
            img.width = int(img.height * aspect)
            img.anchor = f'A{row}'
            ws.add_image(img)
        except Exception:
            pass

    # Header
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    ws.cell(row=row, column=2, value="S T U N D E N P L A N").font = TITLE_FONT
    ws.cell(row=row, column=2).alignment = CENTER
    ws.row_dimensions[row].height = 35
    row += 1

    # Subheader
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    ws.cell(row=row, column=2, value=name).font = SUBTITLE_FONT
    ws.cell(row=row, column=2).alignment = CENTER
    ws.row_dimensions[row].height = 30
    row += 2

    # Tabellen-Header
    header_row = row
    headers = ['Stunde'] + DAYS
    header_colors = [COLORS['stunde']] + DAY_COLORS

    for i, (header, color) in enumerate(zip(headers, header_colors)):
        cell = ws.cell(row=header_row, column=2+i, value=header)
        cell.font = HEADER_FONT
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        cell.border = BORDER_FULL
        cell.alignment = CENTER

    # Schedule lookup
    schedule = defaultdict(list)
    for entry in schedule_data:
        schedule[(entry['day'], entry['hour'])].append(entry)

    # Stundenplan-Zeilen
    for hour_idx, (hour, time) in enumerate(zip(HOURS, TIMES)):
        row_subj = header_row + 1 + (hour_idx * 2)
        row_sec = row_subj + 1

        # Stunde + Zeit
        hour_cell = ws.cell(row=row_subj, column=2, value=str(hour))
        hour_cell.font = CELL_FONT
        hour_cell.border = BORDER_TOP
        hour_cell.alignment = BOTTOM
        hour_cell.fill = WHITE_FILL

        time_cell = ws.cell(row=row_sec, column=2, value=time)
        time_cell.font = TIME_FONT
        time_cell.border = BORDER_BOTTOM
        time_cell.alignment = TOP
        time_cell.fill = WHITE_FILL

        # Tage
        for day_idx, day in enumerate(DAYS):
            col = 3 + day_idx
            subj_cell = ws.cell(row=row_subj, column=col)
            sec_cell = ws.cell(row=row_sec, column=col)

            for cell, brd, align in [(subj_cell, BORDER_TOP, BOTTOM), (sec_cell, BORDER_BOTTOM, TOP)]:
                cell.border = brd
                cell.alignment = align
                cell.fill = WHITE_FILL

            subj_cell.font = CELL_FONT
            sec_cell.font = TIME_FONT

            entries = schedule.get((day, hour), [])
            if entries:
                # Deduplizieren: gleiche Gruppe, gleiches Fach, gleiche Klasse/Lehrer = nur einmal
                seen = set()
                unique = []
                for e in entries:
                    secondary = e.get(secondary_field, '')
                    if secondary_field == 'teacher' and teacher_map:
                        secondary = color_to_teacher(e.get('color', 'NONE'), teacher_map)
                    # Key für Deduplizierung: Fach, Sekundärfeld (Lehrer/Klasse), Gruppe
                    key = (e['subject'], secondary, e.get('group'))
                    if key not in seen:
                        seen.add(key)
                        unique.append((e['subject'], secondary, e.get('group')))

                unique.sort(key=lambda x: (x[2] is not None, x[2] or ''))

                subjects = set([f"{s} ({g})" if g else s for s, sec, g in unique if s])
                secondaries = set([sec for s, sec, g in unique if sec])

                subj_cell.value = " / ".join(subjects)
                sec_cell.value = " / ".join(secondaries)

    # Spaltenbreiten (Excel: 1 Einheit ≈ 7 Pixel)
    ws.column_dimensions['A'].width = 6   # 65px
    ws.column_dimensions['H'].width = 6  # 89px
    ws.column_dimensions['B'].width = 14  # 89px
    for col in range(3, 8):
        ws.column_dimensions[get_column_letter(col)].width = 19 #14.5  # 92px

    # Zeilenhöhen
    ws.row_dimensions[header_row].height = 25
    for hour_idx in range(len(HOURS)):
        ws.row_dimensions[header_row + 1 + (hour_idx * 2)].height = 30
        ws.row_dimensions[header_row + 2 + (hour_idx * 2)].height = 25

    return header_row + (len(HOURS) * 2) + 3


def create_sheet_with_timetables(wb, sheet_name, data_dict, secondary_field, teacher_map=None, is_class=True):
    """Erstellt Sheet mit allen Stundenplänen."""
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    current_row = 1
    for key in get_sorted_keys(data_dict, is_class):
        current_row = create_timetable(ws, current_row, key, data_dict[key], secondary_field, teacher_map)
        current_row += 1


def select_files_with_gui():
    """Öffnet tkinter Dialoge zur Dateiauswahl."""
    if not TKINTER_AVAILABLE:
        return None, None

    root = tk.Tk()
    root.withdraw()  # Verstecke Hauptfenster
    root.attributes('-topmost', True)  # Fenster in den Vordergrund

    # Eingabedatei auswählen
    input_file = filedialog.askopenfilename(
        title="Stundenplan-Datei auswählen",
        filetypes=[("Excel-Dateien", "*.xlsx"), ("Alle Dateien", "*.*")]
    )

    if not input_file:
        root.destroy()
        return None, None

    # Standard-Ausgabename vorschlagen
    base = os.path.splitext(input_file)[0]
    default_output = f"{base}MitSchülerUndLehrerPlänen.xlsx"
    default_dir = os.path.dirname(input_file)
    default_name = os.path.basename(default_output)

    # Ausgabedatei auswählen
    output_file = filedialog.asksaveasfilename(
        title="Ausgabedatei speichern unter",
        initialdir=default_dir,
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel-Dateien", "*.xlsx"), ("Alle Dateien", "*.*")]
    )

    root.destroy()

    if not output_file:
        return None, None

    return input_file, output_file


def main():
    parser = argparse.ArgumentParser(
        description='Stundenplan-Generator: Erstellt individuelle Stundenpläne pro Klasse und pro Lehrer.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Beispiele:
    python generate_timetables.py stundenplan.xlsx ausgabe.xlsx
    python generate_timetables.py -i stundenplan.xlsx -o ausgabe.xlsx
    python generate_timetables.py  # Öffnet Dateiauswahl-Dialog
        '''
    )
    parser.add_argument('input', nargs='?', help='Eingabe Excel-Datei mit Stundenplan-Sheet')
    parser.add_argument('output', nargs='?', help='Ausgabe Excel-Datei')
    parser.add_argument('-i', '--input-file', dest='input_file', help='Eingabe Excel-Datei (Alternative)')
    parser.add_argument('-o', '--output-file', dest='output_file', help='Ausgabe Excel-Datei (Alternative)')

    args = parser.parse_args()

    # Bestimme Input/Output
    input_file = args.input_file or args.input
    output_file = args.output_file or args.output

    # Wenn keine Argumente, versuche GUI
    if not input_file:
        if TKINTER_AVAILABLE:
            print("Keine Eingabedatei angegeben. Öffne Dateiauswahl-Dialog...")
            input_file, output_file = select_files_with_gui()

            if not input_file:
                print("Keine Datei ausgewählt. Beende.")
                sys.exit(0)
        else:
            parser.error('Eingabedatei erforderlich. Verwendung: python generate_timetables.py <eingabe.xlsx> <ausgabe.xlsx>')

    if not output_file:
        # Default: eingabe_MitSchülerUndLehrerPlänen.xlsx
        base = os.path.splitext(input_file)[0]
        output_file = f"{base}MitSchülerUndLehrerPlänen.xlsx"
        print(f"Keine Ausgabedatei angegeben, verwende: {output_file}")

    if not os.path.exists(input_file):
        print(f"FEHLER: Eingabedatei nicht gefunden: {input_file}", file=sys.stderr)
        sys.exit(1)

    print(f"Stundenplan-Generator")
    print(f"=" * 40)
    print(f"Eingabe:  {input_file}")
    print(f"Ausgabe:  {output_file}")
    print()

    # Lade Workbook
    try:
        print("Lade Excel-Datei...")
        wb = openpyxl.load_workbook(input_file)
    except Exception as e:
        print(f"FEHLER: Konnte Datei nicht laden: {e}", file=sys.stderr)
        sys.exit(1)

    if 'Stundenplan' not in wb.sheetnames:
        print("FEHLER: Sheet 'Stundenplan' nicht gefunden!", file=sys.stderr)
        print(f"Verfügbare Sheets: {wb.sheetnames}", file=sys.stderr)
        sys.exit(1)

    ws_source = wb['Stundenplan']

    print("Parse Stundenplan-Daten...")
    teacher_map = parse_teacher_colors(ws_source)
    classes_data, teachers_data = parse_stundenplan_sheet(ws_source, teacher_map)

    print(f"Gefundene Klassen: {get_sorted_keys(classes_data, True)}")
    print(f"Gefundene Lehrer:  {get_sorted_keys(teachers_data, False)}")

    # Logo-Pfad relativ zur Eingabedatei setzen
    input_dir = os.path.dirname(os.path.abspath(input_file))
    original_cwd = os.getcwd()

    if input_dir:
        os.chdir(input_dir)

    # Erstelle Sheets
    print("Erstelle Stundenpläne pro Klasse...")
    create_sheet_with_timetables(wb, 'Pro Klasse', classes_data, 'teacher', teacher_map, is_class=True)

    print("Erstelle Stundenpläne pro Lehrer...")
    create_sheet_with_timetables(wb, 'Pro Lehrer', teachers_data, 'class', None, is_class=False)

    # Zurück zum ursprünglichen Verzeichnis
    os.chdir(original_cwd)

    # Speichern
    try:
        print(f"Speichere als: {output_file}")
        wb.save(output_file)
        print()
        print("=" * 40)
        print("FERTIG! Stundenpläne wurden erfolgreich erstellt.")
        print(f"Ausgabedatei: {output_file}")
    except Exception as e:
        print(f"FEHLER: Konnte Datei nicht speichern: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
