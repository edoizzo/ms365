import msal

def get_token_delegated(tenant_id,client_id,  scopes):
    """
    Ottiene un token OAuth2 con autenticazione delegata (device code flow).
    Restituisce access_token o None in caso di errore.
    """
    print(f"Connecting user to MS365: tId = [{tenant_id}] cId= [{client_id}]")

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(client_id, authority=authority)

    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(scopes, account=accounts[0])
    else:
        result = None

    if not result:
        flow = app.initiate_device_flow(scopes=scopes)
        if "user_code" not in flow:
            raise Exception("Errore nell'inizializzazione del device flow")
        print(flow["message"])  # Istruzioni per l'utente
        result = app.acquire_token_by_device_flow(flow)

    if "access_token" in result:
        return result["access_token"]
    else:
        print("Errore autenticazione:", result.get("error_description"))
        return None


def get_token_application(tenant_id,client_id, client_secret,  scopes):
    """
    Ottiene un token OAuth2 con autenticazione applicazione (client credentials flow).
    Restituisce access_token o None in caso di errore.
    """
    print(f"Connecting Application to MS365: tId = [{tenant_id}] cId= [{client_id}]")

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.ConfidentialClientApplication(
        client_id,
        client_credential=client_secret,
        authority=authority
    )

    result = app.acquire_token_for_client(scopes=scopes)
    if "access_token" in result:
        return result["access_token"]
    else:
        print("Errore autenticazione:", result.get("error_description"))
        return None
