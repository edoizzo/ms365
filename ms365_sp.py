import requests
from urllib.parse import urlparse

def get_site_id(token, site):
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json"
    }
    if site.startswith("http"):
        parsed = urlparse(site)
        site = f"{parsed.netloc}:{parsed.path}"  # e.g. mytenant.sharepoint.com:/sites/mysite

    url_site = f"https://graph.microsoft.com/v1.0/sites/{site}"
    resp = requests.get(url_site, headers=headers)
    if not resp.ok:
        raise Exception(f"Errore ottenimento site info: {resp.status_code} {resp.text}")
    return resp.json().get("id")

def check_sp_list(token, site_id, list_name, expected_columns):
    """
    Controlla che la lista esista e contenga le colonne attese.

    Args:
        token (str): token MS Graph
        site (str): site url o site id
        list_name (str): nome lista SharePoint
        expected_columns (List[str]): lista di nomi colonne attese (es. ["Title", "from", "subject"])

    Returns:
        bool: True se lista e colonne esistono, altrimenti solleva eccezione
    """
	
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json"
    }

    # Ottieni lista
    url_list = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_name}"
    resp = requests.get(url_list, headers=headers)
    if not resp.ok:
        raise Exception(f"Lista '{list_name}' non trovata: {resp.status_code} {resp.text}")
    list_id = resp.json().get("id")

    # Ottieni colonne
    url_columns = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/columns"
    resp = requests.get(url_columns, headers=headers)
    if not resp.ok:
        raise Exception(f"Errore ottenimento colonne lista: {resp.status_code} {resp.text}")

    columns = resp.json().get("value", [])
    column_names = set(col["name"] for col in columns)

    missing = [col for col in expected_columns if col not in column_names]
    if missing:
        raise Exception(f"Colonne mancanti nella lista SharePoint: {missing}")

    return True

"""
Inserisce gli item nella lista SharePoint (assume check già fatto)

Args:
	token (str): token MS Graph
	site (str): site url o site id
	list_name (str): nome lista SharePoint
	items (list[dict]): lista dati
	mapping (dict): mappa campi item->colonne lista

Returns:
	list: risultati API per ogni inserimento
"""
def insert2sp_list(token, site, list_name, items, mapping):
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
        "Content-Type": "application/json"
    }
    site_id = get_site_id(token, site)
    expected_cols = list(mapping.values())

    try:
        # Verifica che la lista e le colonne esistano
        check_sp_list(token, site_id, list_name, expected_cols)
    except Exception as e:
        print(f"Errore nella verifica lista SharePoint: {e}")
        return [{"error": str(e)} for _ in items]

    # Se la verifica è ok, procedi con l'inserimento
    url_list = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_name}"
    resp = requests.get(url_list, headers=headers)
    resp.raise_for_status()
    list_id = resp.json().get("id")

    results = []
    for item in items:
        sp_fields = {sp_field: item.get(item_field, "") for item_field, sp_field in mapping.items()}
        url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items"
        data = {"fields": sp_fields}
        r = requests.post(url, headers=headers, json=data)
        if r.ok:
            results.append(r.json())
            item["Status"] = "no_error"
        else:
            results.append({"error": r.text})
            item["Status"] = "error"
            print(f"Errore inserimento item UID={item.get('UID')}: {r.status_code} {r.text}")
    return results
