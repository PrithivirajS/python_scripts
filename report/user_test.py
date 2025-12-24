import requests

ZABBIX_URL = "http://10.10.10.12/zabbix/api_jsonrpc.php"
USERNAME = "Admin"
PASSWORD = "agent@123"
HEADERS = {"Content-Type": "application/json-rpc","User-Agent": "python-zabbix-client"}

# def zabbix_login():
#     payload = {
#         "jsonrpc": "2.0",
#         "method": "user.login",
#         "params": {
#             "user": USERNAME,
#             "password": PASSWORD
#         },
#         "id": 1
#     }

#     try:
#         res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS, timeout=10)
#         res.raise_for_status()  # Raise error for non-200 HTTP responses
#         data = res.json()
#         if "result" in data:
#             return data["result"]
#         else:
#             print("Zabbix login failed. Full response:")
#             print(data)
#             raise Exception("Login failed: 'result' key not found.")
#     except requests.exceptions.RequestException as e:
#         print("Request error:", e)
#         raise
#     except Exception as e:
#         print("General error:", e)
#         raise

def zabbix_login():
    payload = {
        "jsonrpc": "2.0",
        "method": "user.login",
        "params": {
            "user": "Admin",
            "password": "agent@123"
        },
        "id": 1,
        "auth": None
    }
    res = requests.post(ZABBIX_URL, json=payload, headers=HEADERS)
    print ('res')

    try:
        print("Response status:", res.status_code)
        print("Response body:", res.text)  # This will show the actual error
        return res.json()["result"]
    except Exception as e:
        print("Error parsing login response:", e)
        raise
