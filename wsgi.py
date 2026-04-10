import os
from app import app, init_db
from datetime import datetime

# Inject current date into templates
@app.context_processor
def inject_now():
    return {'now': datetime.now().strftime('%d/%m/%Y'), 'today': datetime.now().strftime('%Y-%m-%d')}

# Flash categories fix
app.jinja_env.globals['request'] = None

init_db()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
