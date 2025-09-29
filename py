import requests
from docx import Document
import os
subscription_key = "XXXXXXXXXX"
endpoint = 'https://api.cognitive.microsofttranslator.com'
location = "eastus2"
language = 'pt-br'

def translator_text(text, language):
  path = '/translate'
  construct_url = endpoint + path
  headers = {
    'Ocp-Apim-Subscription-Key': subscription_key,
    'Ocp-Apim-Subscription-Region': location,
    'Content-type': 'application/json',
    'X-ClientTraceId': str(os.urandom(16))
}


def translator_document(patch):
  document = Document(patch)
  for paragraph in document.paragraphs:
    paragraph.text = translator_text(paragraph.text, language)
  document.save(patch)

  body = [{
      'text': text
  }]
  params = {
      'api-version': '3.0',
      'from': 'en',
      'to': language
  }

  request = requests.post(construct_url, params=params, headers=headers, json=body)
  response = request.json()
  return response[0]["translations"][0]["text"]
