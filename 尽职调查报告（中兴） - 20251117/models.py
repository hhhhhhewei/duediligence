from flask_login import UserMixin
from werkzeug.security import generate_password_hash, check_password_hash
from database import db

class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(64), index=True, unique=True, nullable=False)
    password_hash = db.Column(db.String(128))
    role = db.Column(db.String(64), nullable=False) # 'user' or 'admin'

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

    @property
    def is_admin(self):
        return self.role == 'admin'
        
    @staticmethod
    def create_default_users():
        # Check if users already exist
        if User.query.filter_by(username='admin').first() is None:
            admin = User(username='admin', role='admin')
            admin.set_password('admin')
            db.session.add(admin)
        
        if User.query.filter_by(username='user').first() is None:
            user = User(username='user', role='user')
            user.set_password('user')
            db.session.add(user)
            
        db.session.commit()

    def __repr__(self):
        return f'<User {self.username}>'
