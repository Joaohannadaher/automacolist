"""
Salva as credenciais do SharePoint no Windows Credential Manager.
Execute uma vez: python salvar_credenciais.py
"""

import keyring
import getpass

CREDENTIAL_NAME = "AutomacaoSharePoint"

print("=== Salvar credenciais no Windows Credential Manager ===")
print()
username = input("Email corporativo (ex: usuario@suaempresa.com.br): ").strip()
password = getpass.getpass("Senha: ")

keyring.set_password(CREDENTIAL_NAME, "username", username)
keyring.set_password(CREDENTIAL_NAME, "password", password)

print()
print("Credenciais salvas com sucesso no Windows Credential Manager!")
print("Voce pode verificar em: Painel de Controle > Credential Manager > Windows Credentials")
print(f"Procure por entradas com nome '{CREDENTIAL_NAME}'")
