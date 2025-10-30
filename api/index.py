from app import create_app

# Vercel Python runtime expects a WSGI app named `app`
app = create_app()


