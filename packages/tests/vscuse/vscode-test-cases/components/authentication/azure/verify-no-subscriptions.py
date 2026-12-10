import base64
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request


def request_json(request):
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            if response.status != 200:
                raise ValueError("Unexpected HTTP status")
            result = json.load(response)
        if not isinstance(result, dict):
            raise ValueError("Expected a JSON object")
        return result
    except urllib.error.HTTPError as error:
        codes = []
        try:
            payload = json.loads(error.read())
            if isinstance(payload, dict):
                codes = [str(code) for code in payload.get("error_codes", []) if type(code) is int]
        except (ValueError, TypeError):
            pass
        raise ValueError("HTTP " + str(error.code) + "; identity error codes: " + ",".join(codes)) from None


def verify():
    account = os.environ.get("AZURE_NO_SUB_ACCOUNT_NAME", "")
    password = os.environ.get("M365_ACCOUNT_PASSWORD", "")
    if not account or not password or account.count("@") != 1:
        raise ValueError("Dedicated account or shared password is missing")
    domain = account.rsplit("@", 1)[1]
    if not domain or any(
        character not in "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.-"
        for character in domain
    ):
        raise ValueError("Invalid account domain")
    body = urllib.parse.urlencode({
        "client_id": "04b07795-8ddb-461a-bbee-02f9e1bf7b46",
        "grant_type": "password",
        "username": account,
        "password": password,
        "scope": "https://management.azure.com/.default",
    }).encode("utf-8")
    token_response = request_json(urllib.request.Request(
        "https://login.microsoftonline.com/" + domain + "/oauth2/v2.0/token",
        data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    ))
    token = token_response.get("access_token")
    if not isinstance(token, str) or len(token.split(".")) != 3:
        raise ValueError("Authentication did not return an access token")
    encoded_claims = token.split(".")[1]
    claims = json.loads(base64.urlsafe_b64decode(encoded_claims + "=" * (-len(encoded_claims) % 4)))
    if not isinstance(claims, dict):
        raise ValueError("Invalid token claims")
    identity = claims.get("upn") or claims.get("preferred_username") or claims.get("unique_name")
    if not isinstance(identity, str) or identity.casefold() != account.casefold():
        raise ValueError("Authenticated identity does not match the dedicated user")
    url = "https://management.azure.com/subscriptions?api-version=2022-12-01"
    visited = set()
    while url:
        parsed = urllib.parse.urlsplit(url)
        if (
            parsed.scheme != "https"
            or parsed.netloc != "management.azure.com"
            or parsed.path != "/subscriptions"
            or url in visited
            or len(visited) >= 10
        ):
            raise ValueError("Invalid subscription continuation URL")
        visited.add(url)
        subscriptions = request_json(urllib.request.Request(url, headers={"Authorization": "Bearer " + token}))
        if not isinstance(subscriptions.get("value"), list):
            raise ValueError("Subscription response is missing its list")
        if subscriptions["value"]:
            raise ValueError("Dedicated user has accessible Azure subscriptions")
        url = subscriptions.get("nextLink", "")
        if not isinstance(url, str):
            raise ValueError("Invalid subscription continuation value")
    print("VSCUSE_NO_AZURE_SUBSCRIPTIONS_VERIFIED")


try:
    verify()
except ValueError as error:
    message = (
        "No-subscription fixture failed: malformed JSON"
        if isinstance(error, json.JSONDecodeError)
        else "No-subscription fixture failed: " + str(error)
    )
    print(message, file=sys.stderr)
    sys.exit(1)
except Exception:
    print("No-subscription fixture failed: authentication or network response could not be validated", file=sys.stderr)
    sys.exit(1)
