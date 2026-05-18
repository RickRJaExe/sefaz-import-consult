import win32com.client

url = "https://sistemas.sefaz.am.gov.br/dfe-api/gddi/v1/documento-importacao/alive"

cert_nome = input(
    "Digite o nome do certificado: "
)

try:

    http = win32com.client.Dispatch(
        "WinHttp.WinHttpRequest.5.1"
    )

    http.Open(
        "GET",
        url,
        False
    )

    http.SetClientCertificate(
        f"CURRENT_USER\\MY\\{cert_nome}"
    )

    http.Send()

    print("\nSTATUS:")
    print(http.Status)

    print("\nRESPOSTA:")
    print(http.ResponseText)

except Exception as e:

    print("\nERRO:")
    print(str(e))