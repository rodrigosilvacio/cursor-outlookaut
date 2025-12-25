# Automação de Resposta de E-mails - Outlook

Script Python para responder automaticamente a todos os e-mails não lidos no Outlook do Windows.

## Requisitos

- Windows com Outlook instalado e configurado
- Python 3.6 ou superior
- Biblioteca `pywin32`

## Instalação

1. Instale as dependências:
```bash
pip install -r requirements.txt
```

Ou instale diretamente:
```bash
pip install pywin32
```

## Uso

Execute o script:
```bash
python outlook_auto_reply.py
```

O script irá:
1. Conectar-se ao Outlook
2. Acessar a Caixa de Entrada
3. Encontrar todos os e-mails não lidos
4. Responder cada e-mail com a mensagem padrão
5. Marcar os e-mails como lidos

## Personalização

Para alterar a mensagem de resposta padrão, edite a variável `mensagem_padrao` na função `main()` do script:

```python
mensagem_padrao = "Sua mensagem personalizada aqui."
```

## Funcionalidades

- ✅ Conecta-se ao Outlook via COM
- ✅ Filtra apenas e-mails não lidos
- ✅ Responde automaticamente com mensagem padrão
- ✅ Marca e-mails como lidos após responder
- ✅ Tratamento de erros robusto
- ✅ Estatísticas de processamento

## Avisos

⚠️ **IMPORTANTE**: Este script envia respostas automaticamente. Use com cuidado e teste primeiro em um ambiente de desenvolvimento.

⚠️ Certifique-se de que o Outlook está configurado corretamente antes de executar o script.

## Tratamento de Erros

O script trata os seguintes erros:
- Outlook não instalado ou não acessível
- Falha ao acessar a Caixa de Entrada
- Erros ao enviar respostas individuais
- E-mails corrompidos ou inacessíveis

