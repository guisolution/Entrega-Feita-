"""Inicializador do painel web local de canhotos."""
import os

from flask import Response

from app_web import criar_app

app = criar_app()


@app.get('/manus-routes.json')
def manifest_rotas():
    """Manifesto de página única gerado em memória para o Preview do site."""
    conteudo = '{"routes":[{"path":"/","title":"Extração Excel para SAP"},{"path":"/mobile","title":"Captura de canhoto"}]}'
    return Response(conteudo, content_type='application/json; charset=utf-8')


if __name__ == '__main__':
    host = os.getenv('HOST', '127.0.0.1')
    porta = int(os.getenv('PORT', '5000'))
    app.run(host=host, port=porta, debug=False, threaded=True)
