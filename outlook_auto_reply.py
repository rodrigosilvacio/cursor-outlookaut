"""
Script de automação para responder automaticamente e-mails não lidos no Outlook.

Requisitos:
- Windows com Outlook instalado
- pywin32 instalado (pip install pywin32)
- Outlook configurado e funcionando
"""

import win32com.client
import sys
import traceback


def conectar_outlook():
    """
    Conecta-se à instância do Outlook via COM.
    
    Returns:
        win32com.client: Objeto do Outlook ou None em caso de erro
    """
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        return outlook
    except Exception as e:
        print(f"Erro ao conectar ao Outlook: {e}")
        print("Verifique se o Outlook está instalado e configurado.")
        return None


def obter_caixa_entrada(outlook):
    """
    Obtém a pasta "Caixa de Entrada" do usuário.
    
    Args:
        outlook: Objeto do Outlook
        
    Returns:
        Objeto da pasta Caixa de Entrada ou None em caso de erro
    """
    try:
        namespace = outlook.GetNamespace("MAPI")
        inbox = namespace.GetDefaultFolder(6)  # 6 = olFolderInbox
        return inbox
    except Exception as e:
        print(f"Erro ao acessar a Caixa de Entrada: {e}")
        return None


def responder_email(item, mensagem_padrao="Recebido, entraremos em contato em breve."):
    """
    Responde a um e-mail com uma mensagem padrão.
    
    Args:
        item: Objeto do e-mail a ser respondido
        mensagem_padrao: Texto da resposta padrão
        
    Returns:
        bool: True se a resposta foi enviada com sucesso, False caso contrário
    """
    try:
        # Criar resposta
        resposta = item.Reply()
        
        # Definir o corpo da mensagem
        resposta.Body = mensagem_padrao
        
        # Enviar a resposta
        resposta.Send()
        
        print(f"✓ Resposta enviada para: {item.SenderName} ({item.SenderEmailAddress})")
        return True
        
    except Exception as e:
        print(f"✗ Erro ao responder e-mail de {item.SenderName}: {e}")
        traceback.print_exc()
        return False


def marcar_como_lido(item):
    """
    Marca um e-mail como lido.
    
    Args:
        item: Objeto do e-mail a ser marcado como lido
    """
    try:
        item.UnRead = False
        item.Save()
    except Exception as e:
        print(f"Erro ao marcar e-mail como lido: {e}")


def processar_emails_nao_lidos(mensagem_padrao="Recebido, entraremos em contato em breve."):
    """
    Processa todos os e-mails não lidos na Caixa de Entrada.
    
    Args:
        mensagem_padrao: Texto da resposta padrão
        
    Returns:
        dict: Estatísticas do processamento
    """
    stats = {
        'total': 0,
        'respondidos': 0,
        'erros': 0
    }
    
    # Conectar ao Outlook
    print("Conectando ao Outlook...")
    outlook = conectar_outlook()
    if not outlook:
        return stats
    
    # Obter Caixa de Entrada
    print("Acessando Caixa de Entrada...")
    inbox = obter_caixa_entrada(outlook)
    if not inbox:
        return stats
    
    # Obter e-mails não lidos
    try:
        # Filtrar apenas e-mails não lidos
        items = inbox.Items
        items = items.Restrict("[UnRead] = True")
        
        # Ordenar por data de recebimento (mais recentes primeiro)
        items.Sort("[ReceivedTime]", True)
        
        stats['total'] = items.Count
        print(f"\nEncontrados {stats['total']} e-mail(s) não lido(s).\n")
        
        if stats['total'] == 0:
            print("Nenhum e-mail não lido encontrado.")
            return stats
        
        # Processar cada e-mail
        for item in items:
            try:
                # Verificar se é um e-mail (não uma reunião ou outro tipo de item)
                if item.Class == 43:  # 43 = olMail
                    print(f"Processando e-mail: {item.Subject}")
                    print(f"  De: {item.SenderName} ({item.SenderEmailAddress})")
                    
                    # Responder o e-mail
                    if responder_email(item, mensagem_padrao):
                        stats['respondidos'] += 1
                        
                        # Marcar como lido
                        marcar_como_lido(item)
                        print(f"  E-mail marcado como lido.\n")
                    else:
                        stats['erros'] += 1
                else:
                    print(f"Item ignorado (não é um e-mail): {item.Subject}\n")
                    
            except Exception as e:
                print(f"Erro ao processar e-mail: {e}")
                stats['erros'] += 1
                traceback.print_exc()
                continue
        
    except Exception as e:
        print(f"Erro ao acessar e-mails: {e}")
        traceback.print_exc()
    
    return stats


def main():
    """
    Função principal do script.
    """
    print("=" * 60)
    print("Automação de Resposta de E-mails - Outlook")
    print("=" * 60)
    print()
    
    # Mensagem padrão de resposta
    mensagem_padrao = "Recebido, entraremos em contato em breve."
    
    # Você pode personalizar a mensagem aqui:
    # mensagem_padrao = "Obrigado pelo seu e-mail. Responderemos em breve."
    
    try:
        # Processar e-mails não lidos
        stats = processar_emails_nao_lidos(mensagem_padrao)
        
        # Exibir estatísticas
        print("=" * 60)
        print("Resumo do Processamento:")
        print(f"  Total de e-mails não lidos: {stats['total']}")
        print(f"  E-mails respondidos: {stats['respondidos']}")
        print(f"  Erros: {stats['erros']}")
        print("=" * 60)
        
    except KeyboardInterrupt:
        print("\n\nOperação cancelada pelo usuário.")
        sys.exit(0)
    except Exception as e:
        print(f"\nErro inesperado: {e}")
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()

