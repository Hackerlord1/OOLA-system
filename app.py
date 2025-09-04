import logging, traceback
import os
import secrets
# from filters import init_filters  # Removed because init_filters is defined below
from datetime import datetime
from wsgiref.validate import validator
from mysql.connector import Error
from mysql.connector.pooling import MySQLConnectionPool
from mysql.connector.errors import PoolError
from geopy.geocoders import Nominatim
from geopy.exc import GeocoderTimedOut, GeocoderServiceError
import pandas as pd
from flask import Blueprint, Flask, render_template, request, redirect, url_for, flash, send_from_directory, session,send_file, Response, get_flashed_messages
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.utils import secure_filename
from werkzeug.security import check_password_hash, generate_password_hash
from flask_wtf import FlaskForm
from wtforms import StringField, PasswordField, SelectField, BooleanField, IntegerField, FloatField, FormField, FieldList, SubmitField, TextAreaField, DateField, HiddenField,validators, DecimalField,RadioField,SelectMultipleField
from wtforms.validators import DataRequired, Optional, NumberRange, Email, Length, ValidationError
from functools import wraps
import pytz
from pytz import timezone
from flask import render_template, flash, redirect, url_for, request, jsonify
from flask_login import login_required, current_user
from flask_wtf import FlaskForm
from wtforms import SelectField, FloatField, IntegerField, FormField, FieldList
from wtforms.validators import DataRequired, NumberRange
from mysql.connector import Error
from flask import abort, g
from flask_moment import Moment
from decimal import Decimal
from flask_wtf.csrf import CSRFProtect, generate_csrf
import json
from io import StringIO
import openpyxl
from math import ceil
import csv
from contextlib import contextmanager
from decimal import Decimal, InvalidOperation
import uuid
import mysql.connector
import io

# from returns import returns_bp



# Initialize Flask app
app = Flask(__name__, static_folder='static')
app.jinja_env.cache = {}
app.config['SECRET_KEY'] = os.getenv("FLASK_SECRET_KEY", secrets.token_hex(16))  # Secure random key if not set
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB file size limit
app.config['WTF_CSRF_ENABLED'] = False  # Disable CSRF for FlaskForm

# Initialize CSRF protection
csrf = CSRFProtect(app)

# Initialize logging
logging.basicConfig(level=logging.INFO, filename='app.log')
logger = logging.getLogger(__name__)
VAT_RATE = Decimal(os.getenv('VAT_RATE', '0.16'))
# MySQL connection pool configuration
pool_config = {
    "pool_name": "oola_pool",
    "pool_size": 10,
    "host": os.getenv("DB_HOST", "localhost"),
    "user": os.getenv("DB_USER", "root"),
    "password": os.getenv("MYSQL_PASSWORD", "password"),
    "database": os.getenv("DB_NAME", "OOLA"),
    "port": 3306
}

# Initialize connection pool
db_pool = None
try:
    db_pool = MySQLConnectionPool(**pool_config)
    logger.info("Database connection pool initialized successfully")
except PoolError as e:
    logger.error(f"Failed to initialize connection pool: {str(e)}", exc_info=True)
    raise
except Exception as e:
    logger.error(f"Error initializing connection pool: {str(e)}", exc_info=True)
    # Fallback to direct connections if pool fails
    db_pool = None

@contextmanager
def connect_to_db():
    conn = None
    try:
        if db_pool:
            conn = db_pool.get_connection()
            logger.debug(f"Database connection acquired from pool: {conn.connection_id}")
        else:
            # Fallback to direct connection if pool isn't available
            conn = mysql.connector.connect(
                host=pool_config['host'],
                user=pool_config['user'],
                password=pool_config['password'],
                database=pool_config['database'],
                port=pool_config['port']
            )
            logger.debug("Database connection created directly (fallback)")
        
        if not conn.is_connected():
            conn.reconnect(attempts=3, delay=1)
            logger.debug("Reconnected to database")
            
        yield conn
        
    except Exception as e:
        pass  # Added to fix 'Expected indented block' error
    app.logger.error(f"Return error order {order_id}: {e}", exc_info=True)
    flash('Return failed', 'error')
    try:
        conn.rollback()
    except Exception:
        pass
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass
# Flask-Login setup
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = "login"

def init_filters(app: Flask):
    logger.info("Initializing filters for Flask app")
    
    @app.template_filter('format_date')
    def format_date(value, format='%Y-%m-%d'):
        """Format a date to the given format"""
        if value is None:
            return ''
        if isinstance(value, str):
            try:
                value = datetime.strptime(value, '%Y-%m-%d')
            except ValueError as e:
                logger.error(f"Failed to parse date: {value}, error: {e}")
                return value
        return value.strftime(format)
    
    @app.template_filter('format_datetime')
    def format_datetime(value, format='%Y-%m-%d %H:%M'):
        if value is None:
            return ''
        if isinstance(value, str):
            try:
                value = datetime.strptime(value, '%Y-%m-%d %H:%M:%S')
            except ValueError:
                logger.error(f"Failed to parse datetime: {value}")
                return ''
        eat_tz = pytz.timezone('Africa/Nairobi')
        eat_dt = value.replace(tzinfo=pytz.UTC).astimezone(eat_tz)
        return eat_dt.strftime(format)
    
    @app.template_filter('format_datetime_input')
    def format_datetime_input(value):
        if value is None:
            return ''
        if isinstance(value, str):
            try:
                value = datetime.strptime(value, '%Y-%m-%d %H:%M:%S')
            except ValueError:
                logger.error(f"Failed to parse datetime for input: {value}")
                return ''
        eat_tz = pytz.timezone('Africa/Nairobi')
        eat_dt = value.replace(tzinfo=pytz.UTC).astimezone(eat_tz)
        return eat_dt.strftime('%Y-%m-%dT%H:%M')
    
    # In your app.py, modify the currency filter to handle None/Undefined values
    @app.template_filter('currency')
    def currency(value):
        if value is None:
            return "KES 0.00"
        try:
            return f'KES {float(value):,.2f}'
        except (ValueError, TypeError):
            return "KES 0.00"

    @app.template_filter('floatformat')
    def floatformat(value, decimals=2):
        try:
            return f"{float(value):.{decimals}f}"
        except (ValueError, TypeError):
            return value

    @app.template_filter('safe_floatformat')
    def safe_floatformat(value, decimals=2):
        try:
            return f"{float(value):.{decimals}f}"
        except (ValueError, TypeError):
            return f"0.{decimals * '0'}"
    def format_currency(value):
        try:
            # Ensure value is a number and format with 2 decimal places
            return "{:,.2f}".format(float(value))
        except (ValueError, TypeError):
            return "N/A"  # Fallback for invalid values


    # Manually verify filter registration
    app.jinja_env.filters['floatformat'] = floatformat
    app.jinja_env.filters['format_date'] = format_date
    logger.info("format_date filter registered")
    app.jinja_env.filters['format_currency'] = format_currency

init_filters(app)
logger.info("Filters initialized successfully")

# Make pytz.timezone available in Jinja2 templates
@app.context_processor
def inject_now():
    return {'now': datetime.now(timezone('Africa/Nairobi'))}

@app.context_processor
def inject_csrf_token():
    return dict(csrf_token=generate_csrf)

# Define stock Blueprint
stock_bp = Blueprint('stock', __name__)
order_bp = Blueprint('order', __name__, template_folder='templates')
returns_bp = Blueprint('returns', __name__)

def role_required(allowed_roles):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                abort(401)  # Unauthorized
            conn = None
            try:
                pass  # TODO: Add your logic here
            except Exception as e:
                logger.error(f"Error in try block: {str(e)}")
                flash(f"An error occurred: {str(e)}", "error")
                pass  # TODO: Add your logic here
            except Exception as e:
                logger.error(f"Error in try block: {str(e)}")
                flash(f"An error occurred: {str(e)}", "error")
                conn = connect_to_db()
                if not conn:
                    abort(500)  # Server error
                cursor = conn.cursor(dictionary=True)
                cursor.execute("""
                    SELECT r.role_name
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    WHERE u.user_id = %s
                """, (current_user.user_id,))
                role = cursor.fetchone()
                if not role or role['role_name'] not in allowed_roles:
                    abort(403)  # Forbidden
                return f(*args, **kwargs)
            except Exception as e:
                logger.error(f"Error checking role: {str(e)}")
                abort(500)  # Server error
            finally:
                if conn:
                    cursor.close()
                    conn.close()
        return decorated_function
    return decorator

    

class ReturnItemForm(FlaskForm):
    order_item_id = HiddenField('Order Item ID', validators=[validators.DataRequired()])
    product_name = StringField('Product', render_kw={'readonly': True})
    original_ctns = IntegerField('Original Cases', render_kw={'readonly': True}, validators=[validators.NumberRange(min=0)])
    original_dzns = IntegerField('Original Dozens', render_kw={'readonly': True}, validators=[validators.NumberRange(min=0)])
    original_pcs = IntegerField('Original Pieces', render_kw={'readonly': True}, validators=[validators.NumberRange(min=0)])
    total_pieces = IntegerField('Total Pieces', validators=[validators.NumberRange(min=0)])
    ctns = IntegerField('Cartons', validators=[validators.NumberRange(min=0)])
    dzns = IntegerField('Dozens', validators=[validators.NumberRange(min=0)])
    pcs = IntegerField('Pieces', validators=[validators.NumberRange(min=0)])
    reason = StringField('Reason', validators=[validators.DataRequired(), validators.Length(max=255)])

    def validate_return_ctns(self, field):
        if field.data > self.original_ctns.data:
            raise ValidationError('Return cases cannot exceed original cases.')
    
    def validate_return_dzns(self, field):
        if field.data > self.original_dzns.data:
            raise ValidationError('Return dozens cannot exceed original dozens.')
    
    def validate_return_pcs(self, field):
        if field.data > self.original_pcs.data:
            raise ValidationError('Return pieces cannot exceed original pieces.')
        
def validate_total_pieces(self, field):
        if field.data > 0:
            pieces_per_case = self.data.get('pieces_per_case', 12)  # Fetched in backend
            calculated_total = self.ctns.data * pieces_per_case + self.dzns.data * 12 + self.pcs.data
            if calculated_total != field.data:
                raise validator.ValidationError('Total pieces do not match calculated cartons, dozens, and pieces.')
            if self.ctns.data > self.original_ctns.data:
                raise validator.ValidationError('Return cases cannot exceed original cases.')
            if self.dzns.data > self.original_dzns.data:
                raise validator.ValidationError('Return dozens cannot exceed original dozens.')
            if self.pcs.data > self.original_pcs.data:
                raise validator.ValidationError('Return pieces cannot exceed original pieces.')



class ReturnForm(FlaskForm):
    warehouse_id = IntegerField('Warehouse ID', validators=[validators.DataRequired()])
    items = FieldList(FormField(ReturnItemForm), min_entries=0)

# Add this near the top with other form classes
class OutletForm(FlaskForm):
    name = StringField('Name', validators=[DataRequired()])
    outlet_type = SelectField('Outlet Type', validators=[DataRequired()], choices=[
        ('wholesale', 'Wholesale'),
        ('retaidef rol', 'Retail'),
        ('supermarket', 'Supermarket'),
        ('pharmacy', 'Pharmacy'),
        ('convenience_store', 'Convenience Store'),
        ('distributor', 'Distributor'),
        ('online_store', 'Online Store')
    ])
    phone = StringField('Phone', validators=[DataRequired()])
    email = StringField('Email', validators=[Email()])
    latitude = StringField('Latitude', validators=[DataRequired()])
    longitude = StringField('Longitude', validators=[DataRequired()])
    area = StringField('Area')
    territory = StringField('Territory')
    building_description = StringField('Building Description')
    kra_pin = StringField('KRA PIN')
    rep_id = SelectField('Sales Rep', coerce=int)
    status = SelectField('Status', choices=[
        ('Pending', 'Pending'),
        ('Approved', 'Approved'),
        ('Inactive', 'Inactive')
    ])

class RegistrationForm(FlaskForm):
    first_name = StringField('First Name', validators=[DataRequired()])
    last_name = StringField('Last Name', validators=[DataRequired()])
    phone = StringField('Phone')
    email = StringField('Email', validators=[DataRequired(), Email()])
    username = StringField('Username', validators=[DataRequired(), Length(min=4)])
    password = PasswordField('Password', validators=[DataRequired(), Length(min=8)])
    role_id = SelectField('Role', validators=[DataRequired()], coerce=int)
    warehouse_id = SelectField('Warehouse', coerce=int)

class LoginForm(FlaskForm):
    username = StringField('Username', validators=[DataRequired()])
    password = PasswordField('Password', validators=[DataRequired()])
    remember_me = BooleanField('Remember me')

# Form for individual order item
class OrderItemForm(FlaskForm):
    product_id = SelectField('Product', coerce=int, validators=[DataRequired()], choices=[])
    ctns = IntegerField('Cartons', default=0, validators=[NumberRange(min=0)])
    dzns = IntegerField('Dozens', default=0, validators=[NumberRange(min=0)])
    pcs = IntegerField('Pieces', default=0, validators=[NumberRange(min=0)])

    def __init__(self, *args, **kwargs):
        products = kwargs.pop('products', None)
        super(OrderItemForm, self).__init__(*args, **kwargs)
        if products:
            self.product_id.choices = [
                (p['product_id'], f"{p['name']} (Price: {Decimal(str(p['price_inc'])):.2f})")
                for p in products
            ]
        else:
            self.product_id.choices = [(0, 'No products available')]

class OrderForm(FlaskForm):
    outlet_id = SelectField('Outlet', coerce=int, validators=[DataRequired()])
    items = FieldList(FormField(OrderItemForm), min_entries=1)
    submit = SubmitField('Add Products')

    def validate(self):
        if not super().validate():
            return False
            
        # Validate at least one quantity field has value
        for item in self.items:
            if item.ctns.data == 0 and item.dzns.data == 0 and item.pcs.data == 0:
                item.ctns.errors.append("At least one quantity must be greater than zero")
                return False
        return True

    # Workaround for older Flask-WTF versions
    def validate_on_submit(self):
        logger.debug("Checking validate_on_submit")
        if not self.is_submitted():
            logger.debug("Form not submitted")
            return False
        try:
            return self.validate()
        except TypeError as e:
            logger.error(f"validate_on_submit error: {str(e)}")
            # Fallback for older Flask-WTF versions
            return super(FlaskForm, self).validate()

def update_order_totals(cursor, order_id):
    """Helper function to recalculate order totals after modifications"""
    cursor.execute("""
        SELECT 
            SUM(amount_excl_vat) as amount_excl_vat,
            SUM(vat_amount) as vat_amount,
            SUM(discount_amount) as discount_amount,
            SUM(total_amount) as total_amount
        FROM order_items
        WHERE order_id = %s
    """, (order_id,))
    totals = cursor.fetchone()
    
    cursor.execute("""
        UPDATE orders SET
            amount_excl_vat = %s,
            vat_amount = %s,
            discount_amount = %s,
            total_amount = %s
        WHERE order_id = %s
    """, (
        totals['amount_excl_vat'] or 0,
        totals['vat_amount'] or 0,
        totals['discount_amount'] or 0,
        totals['total_amount'] or 0,
        order_id
    ))

def calculate_total_pieces(ctns, dzns, pcs, pieces_per_case):
    """Calculate total pieces from cartons, dozens, and pieces"""
    try:
        ctns = int(ctns) if ctns is not None else 0
        dzns = int(dzns) if dzns is not None else 0
        pcs = int(pcs) if pcs is not None else 0
        pieces_per_case = int(pieces_per_case) if pieces_per_case is not None else 1
        
        return (ctns * pieces_per_case) + (dzns * 12) + pcs
    except (ValueError, TypeError) as e:
        logger.error(f"Error calculating total pieces: {str(e)}")
        return 0

def calculate_discount(product_id, quantity, unit_price):
    """Calculate applicable discounts for a product"""
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Get product category
                cursor.execute("SELECT category_id FROM products WHERE product_id = %s", (product_id,))
                product = cursor.fetchone()
                category_id = product['category_id'] if product else None
                
                # Get active promotions
                cursor.execute("""
                    SELECT * FROM promotions
                    WHERE start_date <= CURDATE()
                      AND (end_date IS NULL OR end_date >= CURDATE())
                      AND (
                          product_id = %s OR 
                          (category_id = %s AND category_id IS NOT NULL) OR
                          free_product_id = %s
                      )
                    ORDER BY priority DESC
                    LIMIT 1
                """, (product_id, category_id, product_id))
                promotion = cursor.fetchone()
                
                if not promotion:
                    return 0, None, []
                
                discount_amount = 0
                free_items = []
                
                if promotion['discount_type'] == 'btgtf':
                    # Buy X Get Y Free promotion
                    if quantity >= promotion['min_quantity']:
                        free_qty = (quantity // promotion['min_quantity']) * promotion['free_quantity']
                        free_product_id = promotion['free_product_id'] or product_id
                        free_items.append({
                            'product_id': free_product_id,
                            'quantity': free_qty
                        })
                elif promotion['discount_type'] in ['percentage', 'category']:
                    discount_percentage = float(promotion['discount_percentage'] or 0)
                    discount_amount = (unit_price * quantity) * (discount_percentage / 100.0)
                else:  # fixed amount
                    discount_amount = float(promotion['discount_amount'] or 0) * quantity
                
                return discount_amount, promotion['promotion_id'], free_items
    except Exception as e:
        logger.error(f"Error calculating discount: {str(e)}")
        return 0, None, []

def pieces_to_units(total_pieces, pieces_per_case):
    """Convert total pieces to (cases, dozen, pieces)"""
    cases = total_pieces // pieces_per_case
    remaining = total_pieces % pieces_per_case
    dozen = remaining // 12
    pieces = remaining % 12
    return cases, dozen, pieces

def units_to_pieces(cases, dozen, pieces, pieces_per_case):
    """Convert units to total pieces"""
    return (cases * pieces_per_case) + (dozen * 12) + pieces

# Form classes (only relevant ones included for brevity)
class PJPOutletAssignmentForm(FlaskForm):
    day_of_week = SelectField('Day of Week', choices=[
        ('Monday', 'Monday'),
        ('Tuesday', 'Tuesday'),
        ('Wednesday', 'Wednesday'),
        ('Thursday', 'Thursday'),
        ('Friday', 'Friday'),
        ('Saturday', 'Saturday'),
        ('Sunday', 'Sunday')
    ], validators=[DataRequired()])
    submit = SubmitField('Assign Outlet')

DAYS_OF_WEEK = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
STATUS_CHOICES = ['Pending', 'Approved', 'Inactive']
PENDING_STATUSES = ['Pending']

# Permission decorator
def requires_permission(permission):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.has_permission(permission):
                logger.warning(f"Permission denied for user {current_user.username} on route requiring '{permission}'")
                flash(f"You don't have permission to access this page ({permission})", "error")
                return redirect(url_for('index'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator


class PJPForm(FlaskForm):
    # No need for specific fields here since we're creating them dynamically
    submit = SubmitField('Save Schedule')

    def __init__(self, *args, **kwargs):
        super(PJPForm, self).__init__(*args, **kwargs)
        # This will hold our dynamic fields
        self.dynamic_fields = {}


# User class for Flask-Login
class User(UserMixin):
    def __init__(self, user_id, username, first_name, role_id=None, role_name=None, warehouse_id=None):
        self.id = user_id
        self.username = username
        self.first_name = first_name
        self.role_id = role_id
        self.role_name = role_name
        self.warehouse_id = warehouse_id
        self.permissions = self.load_permissions()

    def load_permissions(self):
        """Load permissions for the user's role from the database."""
        permissions = set()
        conn = connect_to_db()
        if conn:
            try:
                cursor = conn.cursor()
                cursor.execute("""
                    SELECT p.permission_name
                    FROM permissions p
                    JOIN role_permissions rp ON p.permission_id = rp.permission_id
                    WHERE rp.role_id = %s
                """, (self.role_id,))
                permissions = {row[0] for row in cursor.fetchall()}
            except Exception as e:
                logger.error(f"Error loading permissions for user {self.id}: {str(e)}")
            finally:
                cursor.close()
                conn.close()
        return permissions

    def has_permission(self, permission_name):
        "Check if the user has a specific permission."
        # Fallback: Allow login if no permissions are loaded (e.g., Admin role)
        if not self.permissions and self.role_name == 'Admin':
            return True
        return permission_name in self.permissions


class PromotionForm(FlaskForm):
    # Existing fields
    name = StringField('Promotion Name', validators=[DataRequired()])
    description = TextAreaField('Description', validators=[Optional()])
    discount_type = SelectField('Discount Type', choices=[
        ('percentage', 'Percentage Discount'),
        ('fixed', 'Fixed Amount Discount'),
        ('category', 'Category Discount'),
        ('btgtf', 'Buy X Get Y Free')
    ], validators=[DataRequired()])
    discount_value = FloatField('Discount Value', validators=[Optional(), NumberRange(min=0)])
    start_date = DateField('Start Date', format='%Y-%m-%d', validators=[DataRequired()])
    end_date = DateField('End Date', format='%Y-%m-%d', validators=[Optional()])
    product_id = SelectField('Product', coerce=int, validators=[Optional()])
    category_id = SelectField('Category', coerce=int, validators=[Optional()])
    min_quantity = IntegerField('Minimum Quantity', validators=[Optional(), NumberRange(min=1)])
    free_quantity = IntegerField('Free Quantity', validators=[Optional(), NumberRange(min=1)])
    free_product_id = SelectField('Free Product', coerce=int, validators=[Optional()])
    free_category_id = SelectField('Free Category', coerce=int, validators=[Optional()])
    priority = IntegerField('Priority', validators=[DataRequired(), NumberRange(min=1, max=10)])
    
    # New field
    outlet_types = SelectMultipleField(
        'Applicable Outlet Types',
        coerce=int,
        validators=[Optional()],
        render_kw={'class': 'select2-multiple', 'multiple': 'multiple'}
    )
    
    submit = SubmitField('Save Promotion')

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Populate product dropdowns (existing)
                cursor.execute("SELECT product_id, name FROM products ORDER BY name")
                self.product_id.choices = [(0, 'None')] + [(p['product_id'], p['name']) for p in cursor.fetchall()]
                self.free_product_id.choices = self.product_id.choices
                
                # Populate category dropdowns (existing)
                cursor.execute("SELECT category_id, name FROM categories ORDER BY name")
                self.category_id.choices = [(0, 'None')] + [(c['category_id'], c['name']) for c in cursor.fetchall()]
                self.free_category_id.choices = self.category_id.choices
                
                # Populate outlet types (new)
                cursor.execute("SELECT outlet_type_id, outlet_type_name FROM outlet_types ORDER BY outlet_type_name")
                self.outlet_types.choices = [(ot['outlet_type_id'], ot['outlet_type_name']) for ot in cursor.fetchall()]

    def validate(self, extra_validators=None):
        if not super().validate(extra_validators):
            return False
        
        # BTGTF validation
        if self.discount_type.data == 'btgtf':
            if not self.min_quantity.data:
                self.min_quantity.errors.append("Buy quantity is required for BTGTF")
                return False
            if not self.free_quantity.data:
                self.free_quantity.errors.append("Free quantity is required for BTGTF")
                return False
            if not (self.product_id.data or self.category_id.data or self.free_product_id.data or self.free_category_id.data):
                self.product_id.errors.append("At least one of Product, Category, Free Product, or Free Category is required for BTGTF")
                return False
        # Non-BTGTF validation
        elif self.discount_type.data in ['percentage', 'fixed', 'category']:
            if not self.discount_value.data:
                self.discount_value.errors.append("Discount value is required for percentage, fixed, or category discounts")
                return False
        # Date validation
        if self.end_date.data and self.start_date.data > self.end_date.data:
            self.end_date.errors.append("End date must be after start date")
            return False
        return True

class PromotionEngine:
    def __init__(self, db_connection):
        self.db = db_connection

    def get_applicable_promotions(self, product_id, outlet_type_id, warehouse_id=None):
        """Get promotions valid for product AND outlet type"""
        with self.db.cursor(dictionary=True) as cursor:
            # Get product category first
            cursor.execute("""
                SELECT p.category_id 
                FROM products p 
                WHERE p.product_id = %s
            """, (product_id,))
            product = cursor.fetchone()
            category_id = product['category_id'] if product else None

            # Get applicable promotions
            cursor.execute("""
                SELECT DISTINCT p.*,
                    pr.name as product_name,
                    c.name as category_name,
                    fpr.name as free_product_name
                FROM promotions p
                LEFT JOIN products pr ON p.product_id = pr.product_id
                LEFT JOIN categories c ON p.category_id = c.category_id
                LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                LEFT JOIN promotion_outlet_types pot ON p.promotion_id = pot.promotion_id
                WHERE (
                    (p.product_id = %s OR 
                    (p.category_id = %s AND %s IS NOT NULL) OR
                    (p.free_product_id = %s)
                )
                AND (pot.outlet_type_id = %s OR NOT EXISTS (
                    SELECT 1 FROM promotion_outlet_types 
                    WHERE promotion_id = p.promotion_id
                ))
                AND p.start_date <= CURRENT_DATE()
                AND (p.end_date IS NULL OR p.end_date >= CURRENT_DATE())
                AND (p.warehouse_id IS NULL OR p.warehouse_id = %s)
                ORDER BY p.priority DESC
            """, (
                product_id,
                category_id, category_id,
                product_id,
                outlet_type_id,
                warehouse_id
            ))
            return cursor.fetchall()
           

    def apply_promotion(self, promotion, product, quantity, unit_price):
        """Apply a single promotion to a product"""
        result = {
            'discount_amount': 0,
            'free_items': [],
            'promotion': promotion
        }
        
        if promotion['discount_type'] == 'percentage':
            discount_pct = Decimal(promotion['discount_percentage']) / 100
            result['discount_amount'] = unit_price * quantity * discount_pct
            
        elif promotion['discount_type'] == 'fixed':
            result['discount_amount'] = Decimal(promotion['discount_amount']) * quantity
            
        elif promotion['discount_type'] == 'btgtf':
            if quantity >= promotion['min_quantity']:
                free_qty = (quantity // promotion['min_quantity']) * promotion['free_quantity']
                if free_qty > 0:
                    result['free_items'].append({
                        'product_id': promotion['free_product_id'] or product['product_id'],
                        'quantity': free_qty,
                        'unit_price': 0,
                        'promotion_id': promotion['promotion_id']
                    })
                    
        elif promotion['discount_type'] == 'category':
            if product['category_id'] == promotion['category_id']:
                discount_pct = Decimal(promotion['discount_percentage']) / 100
                result['discount_amount'] = unit_price * quantity * discount_pct
                
        return result

class OrderCalculator:
    def __init__(self, db_conn):
        self.promotion_engine = PromotionEngine(db_conn)
        self.db = db_conn

    def calculate_order(self, order_items, warehouse_id):
        """Calculate order totals with all promotions applied"""
        calculated_items = []
        all_free_items = []
        applied_promotions = set()
        
        for item in order_items:
            product_id = item['product_id']
            quantity = item['quantity']
            unit_price = item['unit_price']
            
            promotions = self.promotion_engine.get_applicable_promotions(
                product_id, quantity, warehouse_id
            )
            
            item_total = unit_price * quantity
            total_discount = Decimal('0')
            item_free_items = []
            
            for promo in promotions:
                result = self.promotion_engine.apply_promotion(
                    promo, item, quantity, unit_price
                )
                
                if result['discount_amount'] > 0 or result['free_items']:
                    applied_promotions.add(promo['promotion_id'])
                    total_discount += result['discount_amount']
                    item_free_items.extend(result['free_items'])
            
            calculated_items.append({
                **item,
                'original_amount': item_total,
                'discount_amount': float(total_discount),
                'final_amount': float(item_total - total_discount),
                'applied_promotions': [
                    {
                        'id': p['promotion_id'],
                        'name': p['name'],
                        'type': p['discount_type']
                    } for p in promotions if p['promotion_id'] in applied_promotions
                ]
            })
            
            # Process free items
            for free_item in item_free_items:
                with self.db.cursor(dictionary=True) as cursor:
                    cursor.execute("""
                        SELECT name, unit_price, sku_code, is_taxable 
                        FROM products 
                        WHERE product_id = %s
                    """, (free_item['product_id'],))
                    product = cursor.fetchone()
                    
                    free_item.update({
                        'name': product['name'],
                        'sku_code': product['sku_code'],
                        'unit_price': 0,
                        'original_amount': 0,
                        'discount_amount': product['unit_price'] * free_item['quantity'],
                        'final_amount': 0,
                        'is_free': True,
                        'parent_product_id': product_id,
                        'promotion_id': free_item['promotion_id']
                    })
                    all_free_items.append(free_item)
        
        return {
            'items': calculated_items,
            'free_items': all_free_items,
            'applied_promotion_ids': list(applied_promotions)
        }


def process_order_items(order_id, order_items, cursor, warehouse_id):
    """Process order items with discount calculations"""
    VAT_RATE = Decimal('0.16')  # Example VAT rate, adjust as needed
    
    for item in order_items:
        product_id = item['product_id']
        quantity = Decimal(str(item['total_pieces']))
        unit_price = Decimal(str(item['unit_price']))
        
        # Calculate discount
        discount_amount, promotion_id = calculate_discount(product_id, quantity, unit_price)
        
        # Calculate amounts
        amount_excl_vat = (unit_price * quantity) - discount_amount
        vat_amount = amount_excl_vat * VAT_RATE if item['is_taxable'] else Decimal('0.0')
        total_amount = amount_excl_vat + vat_amount
        
        # Insert order item
        cursor.execute("""
            INSERT INTO order_items (
                order_id, product_id, unit_price, discount_amount, promotion_id,
                ctns, dzns, pcs, total_pieces, amount_excl_vat, vat_amount, total_amount
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """, (
            order_id,
            product_id,
            float(unit_price),  # Convert to float for MySQL storage
            float(discount_amount),
            promotion_id,
            item['ctns'],
            item['dzns'],
            item['pcs'],
            float(quantity),
            float(amount_excl_vat),
            float(vat_amount),
            float(total_amount)
        ))
        
        # Update inventory
        cursor.execute("""
            UPDATE inventory
            SET total_pieces = total_pieces - %s
            WHERE product_id = %s AND warehouse_id = %s
        """, (float(quantity), product_id, warehouse_id))

def update_order_summary(order_id, cursor):
    """Update order totals after processing items"""
    cursor.execute("""
        SELECT 
            SUM(amount_excl_vat) as subtotal,
            SUM(vat_amount) as vat,
            SUM(discount_amount) as discount,
            SUM(total_amount) as total
        FROM order_items
        WHERE order_id = %s
    """, (order_id,))
    totals = cursor.fetchone()
    
    cursor.execute("""
        UPDATE orders SET
            amount_excl_vat = %s,
            vat_amount = %s,
            discount_amount = %s,
            total_amount = %s
        WHERE order_id = %s
    """, (
        totals['subtotal'] or 0,
        totals['vat'] or 0,
        totals['discount'] or 0,
        totals['total'] or 0,
        order_id
    ))

@login_manager.user_loader
def load_user(user_id):
    conn = connect_to_db()
    if conn:
        cursor = conn.cursor(dictionary=True)
        cursor.execute("""
            SELECT u.user_id, u.username, u.first_name, u.warehouse_id, 
                   u.role_id, r.role_name
            FROM users u
            JOIN roles r ON u.role_id = r.role_id
            WHERE u.user_id = %s
        """, (user_id,))
        user_data = cursor.fetchone()
        cursor.close()
        conn.close()
        if user_data:
            return User(
                user_id=user_data['user_id'],
                username=user_data['username'],
                first_name=user_data['first_name'],
                role_id=user_data['role_id'],
                role_name=user_data['role_name'],
                warehouse_id=user_data['warehouse_id']
            )
    return None

@app.route('/login', methods=['GET', 'POST'])
def login():
    form = LoginForm()
    if request.method == 'POST' and form.validate_on_submit():
        username = form.username.data.strip()
        password = form.password.data
        conn = connect_to_db()
        if not conn:
            logger.error("Failed to connect to database during login")
            flash("Unable to connect to the database. Please try again later.", "error")
            return render_template('login.html', form=form)
        
        cursor = conn.cursor(dictionary=True)
        try:
            cursor.execute("""
                SELECT u.user_id, u.username, u.first_name, u.password, u.warehouse_id,
                       r.role_id, r.role_name, w.warehouse_name
                FROM users u
                JOIN roles r ON u.role_id = r.role_id
                LEFT JOIN warehouses w ON u.warehouse_id = w.warehouse_id
                WHERE username = %s
            """, (username,))
            user_data = cursor.fetchone()
            
            if not user_data or not check_password_hash(user_data['password'], password):
                logger.warning(f"Login attempt failed: Invalid credentials for username: {username}")
                flash("Invalid username or password", "error")
                return render_template('login.html', form=form)
            
            user = User(
                user_id=user_data['user_id'],
                username=user_data['username'],
                first_name=user_data['first_name'],
                role_id=user_data['role_id'],
                role_name=user_data['role_name'],
                warehouse_id=user_data['warehouse_id']
            )
            login_user(user, remember=form.remember_me.data)
            session['warehouse_id'] = user_data['warehouse_id']
            session['warehouse_name'] = user_data['warehouse_name']
            logger.info(f"User '{username}' logged in successfully")
            flash("Logged in successfully", "success")
            return redirect(url_for('dashboard'))
        
        except Exception as e:
            logger.error(f"Login error for username: {username}: {str(e)}")
            flash(f"An error occurred: {e}", "error")
        finally:
            cursor.close()
            conn.close()
    
    return render_template('login.html', form=form)

def connect_to_db():
    try:
        return db_pool.get_connection()
    except Error as e:
        logger.error(f"Database connection error: {e}")
        return None

ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename):
    if not '.' in filename or len(filename) > 255:
        return False
    ext = filename.rsplit('.', 1)[1].lower()
    return ext in ALLOWED_EXTENSIONS

def create_product_template():
    """Generate an Excel template for product uploads if it doesn't exist."""
    static_folder = os.path.join('static')
    os.makedirs(static_folder, exist_ok=True)
    template_path = os.path.join(static_folder, 'product_template.xlsx')
    if not os.path.exists(template_path):
        columns = ['brand', 'sku_code', 'name', 'size', 'units', 'per_case', 'price_exc', 'tax_rate', 'rrp']
        example_data = [
            {'brand': 'Nike', 'sku_code': 'NK123', 'name': 'Running Shoes', 'size': '10', 'units': 'Pair', 'per_case': 12, 'price_exc': 50.00, 'tax_rate': 16.0, 'rrp': 70.00},
            {'brand': 'Adidas', 'sku_code': 'AD456', 'name': 'Soccer Ball', 'size': '5', 'units': 'Unit', 'per_case': 20, 'price_exc': 20.00, 'tax_rate': 16.0, 'rrp': 30.00},
            {'brand': 'Puma', 'sku_code': 'PM789', 'name': 'T-Shirt', 'size': 'M', 'units': 'Piece', 'per_case': 50, 'price_exc': 15.00, 'tax_rate': 16.0, 'rrp': 25.00}
        ]
        df = pd.DataFrame(example_data, columns=columns)
        df.to_excel(template_path, index=False, engine='openpyxl')
    return template_path

def geocode_address(address):
    try:
        geolocator = Nominatim(user_agent="oola_inventory_system_v1")
        location = geolocator.geocode(address, timeout=10)
        if not location:
            raise ValueError("Could not geocode address")
        return location.latitude, location.longitude
    except (GeocoderTimedOut, GeocoderServiceError) as e:
        raise Exception(f"Geocoding failed: {str(e)}")


@app.route('/')
@login_required
def index():
    return render_template('index.html')

@app.route('/dashboard')
def dashboard():
    return render_template('index.html', 
                         current_date=datetime.now().strftime("%A, %B %d, %Y"))

@stock_bp.route('/manage_inventory')
@login_required
def manage_inventory():
    if not current_user.has_permission('stocks'):
        flash('You do not have permission to access this page.', 'error')
        return redirect(url_for('index'))
    
    try:
        connection = connect_to_db()
        cursor = connection.cursor(dictionary=True)
        
        query = """
            SELECT p.brand, p.name, p.pieces_per_case, i.cases AS ctns, i.dozen AS dzns, i.pieces AS pcs,
                   i.value AS stock_value, i.volume_ton
            FROM inventory i
            JOIN products p ON i.product_id = p.product_id
            WHERE i.warehouse_id = %s
        """
        cursor.execute(query, (current_user.warehouse_id,))
        inventory = cursor.fetchall()
        
        cursor.close()
        return render_template('manage_inventory.html', inventory=inventory)
    except Error as e:
        flash(f'Error fetching inventory: {e}', 'error')
        return redirect(url_for('index'))

@app.route('/logout', methods=['POST'])
@login_required
def logout():
    logout_user()
    flash("Logged out successfully", "success")
    return redirect(url_for('login'))

@app.route('/add_warehouse', methods=['GET', 'POST'])
@login_required
@requires_permission('warehouses')
def add_warehouse():
    if request.method == 'POST':
        name = request.form['name']
        address = request.form['address']
        try:
            latitude, longitude = geocode_address(address)
            conn = connect_to_db()
            if conn:
                cursor = conn.cursor()
                cursor.execute("""
                    INSERT INTO warehouses (warehouse_name, address, latitude, longitude)
                    VALUES (%s, %s, %s, %s)
                """, (name, address, latitude, longitude))
                conn.commit()
                cursor.close()
                conn.close()
                flash(f"Warehouse '{name}' successfully added", "success")
            else:
                flash("Database connection failed", "error")
        except Exception as e:
            logger.error(f"Error adding warehouse: {str(e)}")
            flash(f"Error: {e}", "error")
        return redirect(url_for('index'))
    return render_template('add_warehouse.html')

@app.route('/download_template')
@login_required
@requires_permission('stocks')
def download_template():
    try:
        template_path = create_product_template()
        return send_from_directory('static', 'product_template.xlsx', as_attachment=True)
    except FileNotFoundError:
        flash("Template file not found. Please try again.", "error")
        return redirect(url_for('add_product'))
    except Exception as e:
        logger.error(f"Error serving template: {str(e)}")
        flash(f"Error serving template: {str(e)}", "error")
        return redirect(url_for('add_product'))

@app.route('/add_product', methods=['GET', 'POST'])
@login_required
@requires_permission('stocks')
def add_product():
    logger.debug("Entering add_product route")
    conn = connect_to_db()
    if conn is None:
        flash("Database connection failed.", "error")
        logger.error("connect_to_db() returned None")
        return redirect(url_for('index'))
    
    try:
        with conn:
            cursor = conn.cursor(dictionary=True)
            
            if request.method == 'POST':
                if 'excel_file' in request.files and request.files['excel_file'].filename != '':
                    file = request.files['excel_file']
                    if not allowed_file(file.filename):
                        flash("Invalid file type. Please upload an Excel file (.xlsx or .xls)", "error")
                        logger.error(f"Invalid file type uploaded: {file.filename}")
                        return redirect(url_for('add_product'))
                    
                    filename = secure_filename(file.filename)
                    upload_folder = os.path.join(app.config['UPLOAD_FOLDER'])
                    os.makedirs(upload_folder, exist_ok=True)
                    file_path = os.path.join(upload_folder, filename)
                    file.save(file_path)
                    
                    try:
                        df = pd.read_excel(file_path)
                        expected_columns = ['brand', 'sku_code', 'name', 'size', 'units', 'pieces_per_case', 
                                         'price_no_tax', 'price_inc', 'rrp', 'weight_per_piece', 'is_taxable']
                        if not all(col in df.columns for col in expected_columns):
                            flash("Excel file missing required columns: " + ", ".join(expected_columns), "error")
                            logger.error("Excel file missing required columns")
                            os.remove(file_path)
                            return redirect(url_for('add_product'))
                        
                        for _, row in df.iterrows():
                            brand = str(row['brand']).strip() if pd.notna(row['brand']) else ''
                            sku_code = str(row['sku_code']).strip() if pd.notna(row['sku_code']) else ''
                            name = str(row['name']).strip() if pd.notna(row['name']) else ''
                            size = str(row['size']).strip() if pd.notna(row['size']) else None
                            units = str(row['units']).strip() if pd.notna(row['units']) else ''
                            pieces_per_case = int(row['pieces_per_case']) if pd.notna(row['pieces_per_case']) else 1
                            price_no_tax = float(row['price_no_tax']) if pd.notna(row['price_no_tax']) else 0.00
                            price_inc = float(row['price_inc']) if pd.notna(row['price_inc']) else 0.00
                            rrp = float(row['rrp']) if pd.notna(row['rrp']) else 0.00
                            weight_per_piece = float(row['weight_per_piece']) if pd.notna(row['weight_per_piece']) else None
                            is_taxable = bool(row['is_taxable']) if pd.notna(row['is_taxable']) else True
                            unit_price = round(price_inc / pieces_per_case if is_taxable and pieces_per_case > 0 else 
                                             price_no_tax / pieces_per_case if pieces_per_case > 0 else 0.00, 2)
                            
                            if not all([brand, sku_code, name, units]):
                                flash(f"Skipping row with missing required fields: {name or 'Unknown'}", "error")
                                logger.warning(f"Skipping row with missing fields: {name or 'Unknown'}")
                                continue
                            
                            cursor.execute("""
                                INSERT INTO products (brand, sku_code, name, size, units, pieces_per_case, 
                                                    price_no_tax, price_inc, rrp, weight_per_piece, is_taxable, unit_price)
                                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                            """, (brand, sku_code, name, size, units, pieces_per_case, price_no_tax, price_inc, 
                                  rrp, weight_per_piece, is_taxable, unit_price))
                        
                        conn.commit()
                        flash(f"Successfully added {len(df)} products from Excel file", "success")
                        logger.info(f"Added {len(df)} products from Excel file by user {current_user.id}")
                    except (ValueError, pd.errors.ParserError) as e:
                        conn.rollback()
                        flash(f"Error processing Excel file: {str(e)}", "error")
                        logger.error(f"Error processing Excel file: {str(e)}")
                    finally:
                        if os.path.exists(file_path):
                            os.remove(file_path)
                            logger.debug(f"Removed temporary file: {file_path}")
                
                elif 'brand' in request.form:
                    brand = request.form['brand'].strip()
                    sku_code = request.form['sku_code'].strip()
                    name = request.form['name'].strip()
                    size = request.form['size'].strip() or None
                    units = request.form['units'].strip()
                    pieces_per_case = int(request.form['pieces_per_case']) if request.form['pieces_per_case'] else 1
                    price_no_tax = float(request.form['price_no_tax']) if request.form['price_no_tax'] else 0.00
                    price_inc = float(request.form['price_inc']) if request.form['price_inc'] else 0.00
                    rrp = float(request.form['rrp']) if request.form['rrp'] else 0.00
                    weight_per_piece = float(request.form['weight_per_piece']) if request.form['weight_per_piece'] else None
                    is_taxable = bool(request.form.get('is_taxable', 'off') == 'on')
                    unit_price = round(price_inc / pieces_per_case if is_taxable and pieces_per_case > 0 else 
                                     price_no_tax / pieces_per_case if pieces_per_case > 0 else 0.00, 2)
                    
                    if not all([brand, sku_code, name, units]):
                        flash("All required fields must be filled.", "error")
                        logger.error("Missing required fields in add_product form")
                        return redirect(url_for('add_product'))
                    
                    cursor.execute("""
                        INSERT INTO products (brand, sku_code, name, size, units, pieces_per_case, 
                                            price_no_tax, price_inc, rrp, weight_per_piece, is_taxable, unit_price)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (brand, sku_code, name, size, units, pieces_per_case, price_no_tax, price_inc, 
                          rrp, weight_per_piece, is_taxable, unit_price))
                    conn.commit()
                    flash(f"Product '{name}' added successfully", "success")
                    logger.info(f"Product '{name}' added by user {current_user.id}")
                
                else:
                    flash("No valid input provided", "error")
                    logger.error("No valid input provided in add_product")
                
                return redirect(url_for('index'))
            
            return render_template('add_product.html')
    
    except mysql.connector.Error as e:
        conn.rollback()
        logger.error(f"Database error in add_product: {str(e)}")
        flash(f"Error: {str(e)}", "error")
        return redirect(url_for('add_product'))
    except Exception as e:
        conn.rollback()
        logger.error(f"Unexpected error in add_product: {str(e)}")
        flash(f"Unexpected error: {str(e)}", "error")
        return redirect(url_for('add_product'))
    finally:
        conn.close()

@app.route('/download_product_template')
@login_required
@requires_permission('stocks')
def download_product_template():
    logger.debug("Generating product Excel template")
    try:
        data = {
            'brand': [''],
            'sku_code': [''],
            'name': [''],
            'size': [''],
            'units': [''],
            'pieces_per_case': [1],
            'price_no_tax': [0.00],
            'price_inc': [0.00],
            'rrp': [0.00],
            'weight_per_piece': [0.00],
            'is_taxable': [True]
        }
        df = pd.DataFrame(data)
        
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Products')
            workbook = writer.book
            worksheet = writer.sheets['Products']
            for idx, col in enumerate(df.columns, 1):
                worksheet.cell(row=1, column=idx).comment = openpyxl.comments.Comment(
                    f"Enter {col.replace('_', ' ')} here. Required: {col in ['brand', 'sku_code', 'name', 'units', 'pieces_per_case', 'price_no_tax', 'price_inc', 'rrp']}", 
                    "System"
                )
        
        output.seek(0)
        logger.info(f"Product template downloaded by user {current_user.id}")
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            download_name='product_template.xlsx',
            as_attachment=True
        )
    except Exception as e:
        logger.error(f"Error generating product template: {str(e)}")
        flash(f"Error generating template: {str(e)}", "error")
        return redirect(url_for('add_product'))

@stock_bp.route('/view_products')
@login_required
@requires_permission('stocks')
def view_products():
    conn = connect_to_db()
    if not conn:
        flash('Database connection failed.', 'error')
        return redirect(url_for('dashboard'))
    cursor = conn.cursor(dictionary=True)
    
    try:
        cursor.execute("""
            SELECT product_id, brand, sku_code, name, size, units, pieces_per_case, 
                   price_no_tax, price_inc, rrp, weight_per_piece, last_updated, is_taxable
            FROM products
            ORDER BY name
        """)
        products = cursor.fetchall()
        return render_template('view_products.html', products=products)
    except Error as e:
        flash(f"Error fetching products: {e}", 'error')
        return redirect(url_for('dashboard'))
    finally:
        cursor.close()
        conn.close()


@app.route('/add_outlet', methods=['GET', 'POST'])
@login_required
@requires_permission('outlets')
def add_outlet():
    form = OutletForm()
    
    # Database connection and sales reps lookup
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Get sales reps
                cursor.execute("""
                    SELECT u.user_id, u.username 
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    WHERE r.role_name = 'sales_rep' 
                    ORDER BY u.username
                """)
                sales_reps = cursor.fetchall()
                
                # Populate sales rep choices
                form.rep_id.choices = [(0, 'None')] + [(rep['user_id'], rep['username']) for rep in sales_reps]
                
                if not sales_reps:
                    flash("No sales representatives found. Please add users with the 'sales_rep' role.", "warning")
                    logger.warning("No sales reps found with role 'sales_rep'")

    except Error as e:
        flash("Database connection failed", "error")
        logger.error(f"Database error: {str(e)}")
        return redirect(url_for('index'))

    # Handle form submission
    if form.validate_on_submit():
        try:
            outlet_data = {
                'name': form.name.data,
                'outlet_type_name': form.outlet_type.data,
                'phone': form.phone.data,
                'email': form.email.data,
                'latitude': float(form.latitude.data),
                'longitude': float(form.longitude.data),
                'area': form.area.data,
                'territory': form.territory.data,
                'building_description': form.building_description.data,
                'kra_pin': form.kra_pin.data,
                'rep_id': form.rep_id.data if form.rep_id.data != 0 else None
            }

            with connect_to_db() as conn:
                with conn.cursor() as cursor:
                    # Get outlet type ID
                    cursor.execute(
                        "SELECT outlet_type_id FROM outlet_types WHERE outlet_type_name = %s",
                        (outlet_data['outlet_type_name'],)
                    )
                    outlet_type = cursor.fetchone()
                    
                    if not outlet_type:
                        raise ValueError("Invalid outlet type specified")
                    
                    # Validate sales rep if specified
                    if outlet_data['rep_id']:
                        cursor.execute(
                            "SELECT 1 FROM users WHERE user_id = %s",
                            (outlet_data['rep_id'],))
                        if not cursor.fetchone():
                            raise ValueError("Invalid sales representative specified")
                    
                    # Insert outlet
                    cursor.execute("""
                        INSERT INTO outlets (
                            name, outlet_type_id, phone, email, latitude, longitude, 
                            area, territory, building_description, kra_pin, rep_id, status
                        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 'Pending')
                    """, (
                        outlet_data['name'],
                        outlet_type[0],
                        outlet_data['phone'],
                        outlet_data['email'],
                        outlet_data['latitude'],
                        outlet_data['longitude'],
                        outlet_data['area'],
                        outlet_data['territory'],
                        outlet_data['building_description'],
                        outlet_data['kra_pin'],
                        outlet_data['rep_id']
                    ))
                    conn.commit()
                    
                    flash(f"Outlet '{outlet_data['name']}' added successfully", "success")
                    logger.info(f"New outlet added: {outlet_data['name']}")
                    return redirect(url_for('index'))

        except ValueError as e:
            flash(f"Validation error: {str(e)}", "error")
            logger.error(f"Validation error in add_outlet: {str(e)}")
        except Error as e:
            conn.rollback()
            flash("Database error occurred while adding outlet", "error")
            logger.error(f"Database error in add_outlet: {str(e)}")
        except Exception as e:
            flash("An unexpected error occurred", "error")
            logger.error(f"Unexpected error in add_outlet: {str(e)}")

    return render_template('add_outlet.html', form=form)


@app.route('/mass_import_outlets', methods=['GET', 'POST'])
@login_required
@requires_permission('outlets')
def mass_import_outlets():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('No file part in the request', 'error')
            return redirect(request.url)
        file = request.files['file']
        if file.filename == '':
            flash('No file selected', 'error')
            return redirect(request.url)
        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            try:
                file.save(filepath)
                df = pd.read_excel(filepath)
                
                # Adjust required columns based on whether outlet_id is auto-incremented
                required_columns = ['name', 'outlet_type', 'phone', 'latitude', 'longitude', 
                                   'area', 'territory', 'building_description', 'kra_pin', 'rep_id']
                # Include outlet_id only if it's not auto-incremented
                # required_columns = ['outlet_id', 'name', 'outlet_type', 'phone', 'latitude', 'longitude', 
                #                    'area', 'territory', 'building_description', 'kra_pin', 'rep_id']
                
                if not all(col in df.columns for col in required_columns):
                    flash(f'Excel file missing required columns: {", ".join(required_columns)}', 'error')
                    return redirect(request.url)
                
                conn = connect_to_db()
                if not conn:
                    flash('Database connection failed', 'error')
                    return redirect(request.url)
                
                cursor = conn.cursor(dictionary=True)
                
                # Get valid outlet types
                cursor.execute("SELECT outlet_type_name FROM outlet_types")
                valid_outlet_types = [row['outlet_type_name'] for row in cursor.fetchall()]
                
                # Get valid rep_ids
                cursor.execute("SELECT user_id FROM users")
                valid_rep_ids = [row['user_id'] for row in cursor.fetchall()]
                
                errors = []
                success_count = 0
                
                for index, row in df.iterrows():
                    try:
                        # Skip outlet_id if auto-incremented
                        name = row['name'] if pd.notna(row['name']) else None
                        outlet_type = row['outlet_type'] if pd.notna(row['outlet_type']) else None
                        phone = row['phone'] if pd.notna(row['phone']) else None
                        email = row['email'] if pd.notna(row['email']) else None
                        latitude = float(row['latitude']) if pd.notna(row['latitude']) else None
                        longitude = float(row['longitude']) if pd.notna(row['longitude']) else None
                        area = row['area'] if pd.notna(row['area']) else None
                        territory = row['territory'] if pd.notna(row['territory']) else None
                        building_description = row['building_description'] if pd.notna(row['building_description']) else None
                        kra_pin = row['kra_pin'] if pd.notna(row['kra_pin']) else None
                        rep_id = int(row['rep_id']) if pd.notna(row['rep_id']) else None
                        
                        # If outlet_id is not auto-incremented, validate it
                        # outlet_id = int(row['outlet_id']) if pd.notna(row['outlet_id']) else None
                        
                        if not name or not outlet_type or not phone or not latitude or not longitude:
                            errors.append(f"Row {index + 2}: Missing required fields")
                            continue
                        
                        if outlet_type not in valid_outlet_types:
                            errors.append(f"Row {index + 2}: Invalid outlet type '{outlet_type}'")
                            continue
                        
                        if rep_id and rep_id not in valid_rep_ids:
                            errors.append(f"Row {index + 2}: Invalid rep_id '{rep_id}'")
                            continue
                        
                        # Validate latitude and longitude
                        if not (-90 <= latitude <= 90):
                            errors.append(f"Row {index + 2}: Latitude must be between -90 and 90")
                            continue
                        if not (-180 <= longitude <= 180):
                            errors.append(f"Row {index + 2}: Longitude must be between -180 and 180")
                            continue
                        
                        cursor.execute("SELECT outlet_type_id FROM outlet_types WHERE outlet_type_name = %s", (outlet_type,))
                        outlet_type_id = cursor.fetchone()
                        if not outlet_type_id:
                            errors.append(f"Row {index + 2}: Invalid outlet type '{outlet_type}'")
                            continue
                        outlet_type_id = outlet_type_id['outlet_type_id']
                        
                        # Insert query excluding outlet_id (if auto-incremented)
                        cursor.execute("""
                            INSERT INTO outlets (name, outlet_type_id, phone, email, latitude, longitude, area, territory, 
                                                building_description, kra_pin, rep_id, status)
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        """, (name, outlet_type_id, phone, email, latitude, longitude, area, territory, 
                              building_description, kra_pin, rep_id, 'Pending'))
                        
                        # If outlet_id is not auto-incremented, include it:
                        # cursor.execute("""
                        #     INSERT INTO outlets (outlet_id, name, outlet_type_id, phone, email, latitude, longitude, area, territory, 
                        #                         building_description, kra_pin, rep_id, status)
                        #     VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        # """, (outlet_id, name, outlet_type_id, phone, email, latitude, longitude, area, territory, 
                        #       building_description, kra_pin, rep_id, 'Pending'))
                        
                        success_count += 1
                    except ValueError as e:
                        errors.append(f"Row {index + 2}: Invalid data - {str(e)}")
                    except Exception as e:
                        errors.append(f"Row {index + 2}: Error - {str(e)}")
                
                conn.commit()
                cursor.close()
                conn.close()
                
                if success_count > 0:
                    flash(f"Successfully imported {success_count} outlets", "success")
                if errors:
                    flash("Some rows failed to import: " + "; ".join(errors), "error")
                
            except Exception as e:
                logger.error(f"Error processing file: {str(e)}")
                flash(f"Error processing file: {str(e)}", "error")
            finally:
                if os.path.exists(filepath):
                    os.remove(filepath)
            return redirect(url_for('index'))
        else:
            flash('Invalid file type. Only .xlsx and .xls files are allowed', 'error')
            return redirect(request.url)
    
    return render_template('mass_import_outlets.html')

@app.route('/download_outlet_template')
@login_required
@requires_permission('outlets')
def download_outlet_template():
    try:
        # Exclude outlet_id if auto-incremented
        df = pd.DataFrame(columns=['name', 'outlet_type', 'phone', 'email', 'latitude', 'longitude', 
                                   'area', 'territory', 'building_description', 'kra_pin', 'rep_id'])
        
        conn = connect_to_db()
        if conn:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT outlet_type_name FROM outlet_types")
            outlet_types = [row['outlet_type_name'] for row in cursor.fetchall()]
            cursor.execute("SELECT user_id, username FROM users WHERE role_id = (SELECT role_id FROM roles WHERE role_name = 'sales_rep')")
            sales_reps = [f"{row['user_id']} ({row['username']})" for row in cursor.fetchall()]
            cursor.close()
            conn.close()
        else:
            outlet_types = ['wholesale', 'retail', 'supermarket', 'pharmacy', 'convenience_store', 'distributor', 'online_store']
            sales_reps = ['None']
        
        comments = {
            'name': 'Required: Outlet name (e.g., Main Street Store)',
            'outlet_type': f'Required: Must be one of {", ".join(outlet_types)}',
            'phone': 'Required: Phone number (e.g., +254123456789)',
            'email': 'Optional: Valid email address (e.g., store@example.com)',
            'latitude': 'Required: Latitude between -90 and 90 (e.g., -1.286389)',
            'longitude': 'Required: Longitude between -180 and 180 (e.g., 36.821946)',
            'area': 'Optional: Geographic area (e.g., Westlands)',
            'territory': 'Optional: Sales territory (e.g., Nairobi Region)',
            'building_description': 'Optional: Description of building (e.g., Blue building next to ABC Mall)',
            'kra_pin': 'Optional: KRA PIN (e.g., A123456789B)',
            'rep_id': f'Optional: User ID of sales rep (e.g., {", ".join(sales_reps) or "None"})'
        }
        
        with pd.ExcelWriter('outlet_template.xlsx', engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name='Outlets', index=False)
            worksheet = writer.sheets['Outlets']
            for col, comment in comments.items():
                col_idx = df.columns.get_loc(col)
                worksheet.write_comment(0, col_idx, comment)
        
        return send_file('outlet_template.xlsx', as_attachment=True, download_name='outlet_template.xlsx')
    except Exception as e:
        logger.error(f"Error generating template: {str(e)}")
        flash(f"Error generating template: {str(e)}", "error")
        return redirect(url_for('index'))

@app.route('/outlets_report')
@login_required
@requires_permission('reports')
def outlets_report():
    conn = connect_to_db()
    outlets = []
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("""
                SELECT 
                    o.outlet_id,
                    o.name AS outlet_name,
                    ot.outlet_type_name,
                    o.phone,
                    o.email,
                    o.latitude,
                    o.longitude,
                    o.area,
                    o.territory,
                    o.building_description,
                    o.kra_pin,
                    u.username AS sales_rep,
                    o.status
                FROM outlets o
                JOIN outlet_types ot ON o.outlet_type_id = ot.outlet_type_id
                LEFT JOIN users u ON o.rep_id = u.user_id
                ORDER BY o.name
            """)
            outlets = cursor.fetchall()
            cursor.close()
        except Exception as e:
            logger.error(f"Error fetching outlets report: {str(e)}")
            flash(f"Error fetching outlets report: {str(e)}", "error")
        finally:
            conn.close()
    return render_template('outlets_report.html', outlets=outlets)

@app.route('/place_order', methods=['GET', 'POST'])
@login_required
@requires_permission('orders')
def place_order():
    form = OrderForm()
    warehouse_id = session.get('warehouse_id')

    if not warehouse_id:
        logger.error(f"No warehouse_id in session for user {current_user.id}")
        flash("No warehouse assigned. Please contact an administrator.", "error")
        return redirect(url_for('index'))

    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # ---------- 1.  Existing setup ----------
                cursor.execute("""
                    SELECT o.outlet_id, o.name, ot.outlet_type_id, ot.outlet_type_name,
                           o.phone AS outlet_phone, o.email AS outlet_email
                    FROM outlets o
                    LEFT JOIN outlet_types ot ON o.outlet_type_id = ot.outlet_type_id
                    WHERE o.status = 'Approved'
                    ORDER BY o.name
                """)
                outlets = cursor.fetchall()
                form.outlet_id.choices = [(o['outlet_id'], f"{o['name']} ({o['outlet_type_name'] or 'No Type'})") for o in outlets]

                cursor.execute("""
                    SELECT
                        p.product_id, p.name, p.pieces_per_case, p.price_no_tax, p.price_inc,
                        p.is_taxable, p.category_id,
                        c.name as category_name, p.sku_code, p.brand, p.size,
                        CASE WHEN p.pieces_per_case = 1 THEN 1 ELSE 0 END as is_individual,
                        i.total_pieces
                    FROM products p
                    JOIN inventory i ON p.product_id = i.product_id
                    LEFT JOIN categories c ON p.category_id = c.category_id
                    WHERE i.warehouse_id = %s AND i.total_pieces > 0
                """, (warehouse_id,))
                products = cursor.fetchall()

                for product in products:
                    pieces_per_case = product['pieces_per_case'] or 1
                    product['unit_price'] = round(Decimal(str(product['price_no_tax'])) / Decimal(str(pieces_per_case)), 2)
                    product['display_price'] = product['unit_price']

                for item in form.items:
                    item.product_id.choices = [
                        (p['product_id'], f"{p['name']} (Price per piece: {p['display_price']:.2f})")
                        for p in products
                    ]

                if request.method == 'POST' and form.validate_on_submit():
                    selected_outlet = next((o for o in outlets if o['outlet_id'] == form.outlet_id.data), None)
                    if not selected_outlet or not selected_outlet['outlet_type_id']:
                        flash("Selected outlet has no valid type assigned", "error")
                        return render_template('place_order.html', form=form, products=products)

                    outlet_type_id = selected_outlet['outlet_type_id']
                    order_items = []
                    free_items = []
                    amount_excl_vat = Decimal('0')
                    vat_amount = Decimal('0')
                    internal_discount = Decimal('0')
                    free_items_value = Decimal('0')
                    needs_reconciliation = False
                    applied_promotions = set()

                    # ---------- 2.  Validation ----------
                    for item in form.items.data:
                        product_id = item['product_id']
                        ctns = item['ctns']
                        dzns = item['dzns']
                        pcs = item['pcs']

                        product = next((p for p in products if p['product_id'] == product_id), None)
                        if not product:
                            conn.rollback()
                            flash(f"Product ID {product_id} not found.", "error")
                            return render_template('place_order.html', form=form, products=products)

                        total_pieces = (int(ctns or 0) * int(product['pieces_per_case'] or 1)) + \
                                       (int(dzns or 0) * 12) + int(pcs or 0)

                        if total_pieces <= 0:
                            conn.rollback()
                            flash(f"Quantity must be greater than zero for {product['name']}.", "error")
                            return render_template('place_order.html', form=form, products=products)

                        if total_pieces > product['total_pieces']:
                            conn.rollback()
                            flash(f"Insufficient stock for {product['name']}: {product['total_pieces']} available, {total_pieces} requested", "error")
                            return render_template('place_order.html', form=form, products=products)

                    # ---------- 3.  Promotion engine ----------
                    for item in form.items.data:
                        product_id = item['product_id']
                        ctns = item['ctns']
                        dzns = item['dzns']
                        pcs = item['pcs']

                        product = next((p for p in products if p['product_id'] == product_id), None)
                        total_pieces = (int(ctns or 0) * int(product['pieces_per_case'] or 1)) + \
                                       (int(dzns or 0) * 12) + int(pcs or 0)
                        pieces_per_case = product['pieces_per_case'] or 1
                        unit_price_exc = Decimal(str(product['price_no_tax'])) / Decimal(str(pieces_per_case))
                        unit_price_inc = Decimal(str(product['price_inc'])) / Decimal(str(pieces_per_case))
                        effective_vat_rate = VAT_RATE if product['is_taxable'] else Decimal('0')

                        cursor.execute("""
                            SELECT p.*, pr.name as product_name, c.name as category_name,
                                   fpr.name as free_product_name, fpr.sku_code as free_sku_code
                            FROM promotions p
                            LEFT JOIN products pr ON p.product_id = pr.product_id
                            LEFT JOIN categories c ON p.category_id = c.category_id
                            LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                            LEFT JOIN promotion_outlet_types pot ON p.promotion_id = pot.promotion_id
                            WHERE (p.product_id = %s OR p.category_id = %s)
                              AND (pot.outlet_type_id IS NULL OR pot.outlet_type_id = %s)
                              AND p.start_date <= CURDATE()
                              AND (p.end_date IS NULL OR p.end_date >= CURDATE())
                            ORDER BY p.priority DESC
                        """, (product_id, product['category_id'], outlet_type_id))
                        promotions = cursor.fetchall()

                        item_discount = Decimal('0')
                        item_free_items = []

                        for promo in promotions:
                            promo_discount = Decimal('0')
                            free_qty = 0
                            if promo['discount_type'] == 'percentage':
                                promo_discount = (Decimal(str(promo['discount_percentage'])) / 100) * unit_price_exc * total_pieces
                            elif promo['discount_type'] == 'fixed':
                                promo_discount = Decimal(str(promo['discount_amount'])) * total_pieces
                            elif promo['discount_type'] == 'btgtf' and total_pieces >= promo['min_quantity']:
                                free_qty = (total_pieces // promo['min_quantity']) * promo['free_quantity']
                                if free_qty > 0:
                                    free_item = {
                                        'free_product_id': promo['free_product_id'] or product_id,
                                        'free_product_name': promo['free_product_name'] or product['name'],
                                        'free_quantity': free_qty,
                                        'promotion_id': promo['promotion_id']
                                    }
                                    item_free_items.append(free_item)
                                    free_items_value += (Decimal(str(product['price_no_tax'])) / Decimal(str(product['pieces_per_case']))) * free_qty
                            item_discount += promo_discount
                            applied_promotions.add(promo['promotion_id'])

                        item_amount_excl_vat = (unit_price_exc * total_pieces) - item_discount
                        item_vat_amount = item_amount_excl_vat * effective_vat_rate
                        item_total_amount = item_amount_excl_vat + item_vat_amount

                        order_items.append({
                            'product_id': product_id,
                            'ctns': ctns,
                            'dzns': dzns,
                            'pcs': pcs,
                            'total_pieces': total_pieces,
                            'unit_price': float(unit_price_exc),
                            'amount_excl_vat': float(item_amount_excl_vat),
                            'vat_amount': float(item_vat_amount),
                            'total_amount': float(item_total_amount),
                            'discount_amount': float(item_discount),
                            'promotions': [{'promotion_id': p['promotion_id'], 'promotion_name': p['name']} for p in promotions if p['promotion_id'] in applied_promotions],
                            'is_free': False,
                            'parent_order_item_id': None,
                            'unit_price_exc': float(unit_price_exc),
                            'unit_price_inc': float(unit_price_inc),
                            'discount_unit_exc': float(item_discount / total_pieces) if total_pieces else 0,
                            'vat_rate': float(effective_vat_rate)
                        })
                        free_items.extend(item_free_items)
                        amount_excl_vat += item_amount_excl_vat
                        vat_amount += item_vat_amount
                        internal_discount += item_discount

                    # ---------- 4.  Insert order & items ----------
                    cursor.execute("""
                        INSERT INTO orders (
                            outlet_id, user_id, order_date, status,
                            amount_excl_vat, vat_amount, discount_amount, total_amount,
                            promotions_applied, needs_reconciliation
                        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        form.outlet_id.data, current_user.id, datetime.now(), 'Pending',
                        float(amount_excl_vat), float(vat_amount), float(internal_discount),
                        float(amount_excl_vat + vat_amount), json.dumps(list(applied_promotions)),
                        1 if needs_reconciliation else 0
                    ))
                    order_id = cursor.lastrowid

                    paid_item_ids = []
                    for item in order_items:
                        cursor.execute("""
                            INSERT INTO order_items (
                                order_id, product_id, ctns, dzns, pcs, total_pieces,
                                unit_price, amount_excl_vat, vat_amount, total_amount,
                                discount_amount, promotion_id, is_free_item, parent_order_item_id,
                                unit_price_exc, unit_price_inc, discount_unit_exc, vat_rate
                            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        """, (
                            order_id, item['product_id'], item['ctns'], item['dzns'], item['pcs'],
                            item['total_pieces'], item['unit_price'], item['amount_excl_vat'],
                            item['vat_amount'], item['total_amount'], item['discount_amount'],
                            item['promotions'][0]['promotion_id'] if item['promotions'] else None,
                            item['is_free'], item['parent_order_item_id'],
                            item['unit_price_exc'], item['unit_price_inc'],
                            item['discount_unit_exc'], item['vat_rate']
                        ))
                        item['order_item_id'] = cursor.lastrowid
                        if not item['is_free']:
                            paid_item_ids.append(item['order_item_id'])

                    for item in order_items:
                        if not item['is_free']:
                            parent_order_item_id = item['order_item_id']
                            for free_item in [fi for fi in free_items
                                           if fi['promotion_id'] in [p['promotion_id'] for p in item['promotions']]]:
                                cursor.execute("""
                                    INSERT INTO order_items (
                                        order_id, product_id, ctns, dzns, pcs, total_pieces,
                                        unit_price, amount_excl_vat, vat_amount, total_amount,
                                        discount_amount, promotion_id, is_free_item, parent_order_item_id,
                                        unit_price_exc, unit_price_inc, discount_unit_exc, vat_rate
                                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 0, 0, 0, 0)
                                """, (
                                    order_id, free_item['free_product_id'], 0, 0, free_item['free_quantity'],
                                    free_item['free_quantity'], 0, 0, 0, 0,
                                    0, free_item['promotion_id'], True, parent_order_item_id
                                ))

                    conn.commit()
                    flash(f"Order #{order_id} placed successfully!", "success")
                    return redirect(url_for('orders_dashboard'))

                return render_template('place_order.html', form=form, products=products)

    except Error as e:
        logger.error(f"Database error in place_order: {str(e)}", exc_info=True)
        flash("A database error occurred. Please try again.", "error")
        return render_template('place_order.html', form=form, products=products)
    except Exception as e:
        logger.error(f"Unexpected error in place_order: {str(e)}", exc_info=True)
        flash("An unexpected error occurred. Please try again.", "error")
        return render_template('place_order.html', form=form, products=products)
        
@app.route('/orders_dashboard')
@login_required
@requires_permission('orders')
def orders_dashboard():
    try:
        # Get filter parameters
        status_filter = request.args.get('status', '')
        date_from = request.args.get('date_from', '')
        date_to = request.args.get('date_to', '')
        
        # Validate date inputs
        if date_from:
            try:
                datetime.strptime(date_from, '%Y-%m-%d')
            except ValueError:
                flash("Invalid date_from format.", "error")
                date_from = ''
        if date_to:
            try:
                datetime.strptime(date_to, '%Y-%m-%d')
            except ValueError:
                flash("Invalid date_to format.", "error")
                date_to = ''
        
        # Get database connection
        conn = db_pool.get_connection()
        cursor = conn.cursor(dictionary=True)
        
        # Log dashboard access to order_history
        cursor.execute("""
            INSERT INTO order_history (
                order_id, user_id, action, details, created_at
            ) VALUES (%s, %s, %s, %s, %s)
        """, (
            None,  # No specific order_id for dashboard access
            current_user.id,
            'view_dashboard',
            json.dumps({
                'status_filter': status_filter,
                'date_from': date_from,
                'date_to': date_to
            }),
            datetime.now()
        ))

        # Build query
        query = """
            SELECT o.order_id, o.order_date, o.status, o.total_amount,
                   ot.name AS customer_name, o.is_reconciled
            FROM orders o
            JOIN outlets ot ON o.outlet_id = ot.outlet_id
            WHERE 1=1
        """
        params = []
        
        if status_filter:
            query += " AND o.status = %s"
            params.append(status_filter)
        
        if date_from:
            query += " AND DATE(o.order_date) >= %s"
            params.append(date_from)
            
        if date_to:
            query += " AND DATE(o.order_date) <= %s"
            params.append(date_to)
            
        query += " ORDER BY o.order_date DESC"
        
        cursor.execute(query, params)
        orders = cursor.fetchall()
        
        # Get and clear flash messages to prevent duplicates
        messages = get_flashed_messages(with_categories=True)
        session.pop('_flashes', None)  # Clear flash messages
        
        conn.commit()  # Commit the order_history insert
        return render_template(
            'orders_dashboard.html',
            orders=orders,
            messages=messages,
            status_options=['Pending', 'Open', 'Processing', 'Closed', 'Cancelled'],
            status_filter=status_filter,
            date_from=date_from,
            date_to=date_to
        )
        
    except Error as e:
        logger.error(f"Database error in orders_dashboard: {str(e)}", exc_info=True)
        if 'conn' in locals():
            conn.rollback()
        return render_template('error.html', message="Failed to load orders"), 500
        
    finally:
        if 'cursor' in locals():
            cursor.close()
        if 'conn' in locals():
            conn.close()

@app.route('/reconcile_order/<int:order_id>', methods=['POST'])
@login_required
@requires_permission('orders')
def reconcile_order(order_id):
    """Handle order reconciliation with proper response formatting"""
    is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest'
    
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Lock and validate order
                cursor.execute("""
                    SELECT o.*, ot.warehouse_id 
                    FROM orders o
                    JOIN outlets ot ON o.outlet_id = ot.outlet_id
                    WHERE o.order_id = %s AND o.status != 'Closed'
                    FOR UPDATE
                """, (order_id,))
                order = cursor.fetchone()
                
                if not order:
                    conn.rollback()
                    response = {
                        'success': False,
                        'message': 'Order not found or already closed'
                    }
                    return jsonify(response) if is_ajax else (
                        flash(response['message'], 'error'),
                        redirect(url_for('orders_dashboard'))
                    )
                
                warehouse_id = order['warehouse_id']
                if not warehouse_id:
                    conn.rollback()
                    response = {
                        'success': False,
                        'message': 'No warehouse assigned to order'
                    }
                    return jsonify(response) if is_ajax else (
                        flash(response['message'], 'error'),
                        redirect(url_for('view_order', order_id=order_id))
                    )

                # Get ALL order items with inventory info
                cursor.execute("""
                    SELECT oi.*, p.name as product_name, p.pieces_per_case,
                           i.inventory_id, i.total_pieces as current_stock
                    FROM order_items oi
                    JOIN products p ON oi.product_id = p.product_id
                    JOIN inventory i ON oi.product_id = i.product_id 
                        AND i.warehouse_id = %s
                    WHERE oi.order_id = %s
                    FOR UPDATE
                """, (warehouse_id, order_id))
                all_items = cursor.fetchall()

                # Validate stock
                stock_issues = []
                for item in all_items:
                    if item['total_pieces'] <= 0:
                        stock_issues.append(f"Invalid quantity for {item['product_name']}")
                    elif item['current_stock'] < item['total_pieces']:
                        stock_issues.append(
                            f"Insufficient stock for {item['product_name']} "
                            f"(Available: {item['current_stock']}, Needed: {item['total_pieces']})"
                        )

                if stock_issues:
                    conn.rollback()
                    response = {
                        'success': False,
                        'message': 'Stock issues found',
                        'issues': stock_issues
                    }
                    return jsonify(response) if is_ajax else (
                        flash(' '.join(stock_issues), 'error'),
                        redirect(url_for('view_order', order_id=order_id))
                    )

                # Process deductions
                for item in all_items:
                    if item['is_reconciled']:
                        continue
                        
                    # Calculate quantities
                    pieces_per_case = item['pieces_per_case'] or 12
                    if item['is_free_item']:
                        total_pieces = item['total_pieces']
                        ctns = total_pieces // pieces_per_case
                        remaining = total_pieces % pieces_per_case
                        dzns = remaining // 12
                        pcs = remaining % 12
                    else:
                        ctns = item['ctns']
                        dzns = item['dzns']
                        pcs = item['pcs']
                        total_pieces = item['total_pieces']

                    # Update inventory
                    cursor.execute("""
                        UPDATE inventory
                        SET total_pieces = total_pieces - %s,
                            cases = cases - %s,
                            dozen = dozen - %s,
                            pieces = pieces - %s,
                            last_updated = NOW()
                        WHERE inventory_id = %s
                    """, (total_pieces, ctns, dzns, pcs, item['inventory_id']))

                    # Mark item as reconciled
                    cursor.execute("""
                        UPDATE order_items
                        SET is_reconciled = 1,
                            reconciled_at = NOW(),
                            reconciled_by = %s
                        WHERE order_item_id = %s
                    """, (current_user.id, item['order_item_id']))

                    # Log transaction
                    cursor.execute("""
                        INSERT INTO stock_transactions (
                            product_id, warehouse_id, order_id,
                            promotion_id, quantity, transaction_type,
                            is_promotional, created_by, order_item_id
                        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        item['product_id'], warehouse_id, order_id,
                        item.get('promotion_id'), total_pieces, 'deduction',
                        1 if item['is_free_item'] else 0, current_user.id,
                        item['order_item_id']
                    ))

                # Finalize order
                cursor.execute("""
                    UPDATE orders
                    SET status = 'Closed',
                        reconciled_at = NOW(),
                        reconciled_by = %s,
                        needs_reconciliation = 0
                    WHERE order_id = %s
                """, (current_user.id, order_id))

                conn.commit()
                
                response = {
                    'success': True,
                    'message': f'Order #{order_id} reconciled successfully',
                    'order_id': order_id,
                    'status': 'Closed'
                }
                
                return jsonify(response) if is_ajax else (
                    flash(response['message'], 'success'),
                    redirect(url_for('view_order', order_id=order_id))
                )

    except Error as e:
        logger.error(f"Database error in reconcile_order: {str(e)}", exc_info=True)
        conn.rollback()
        response = {
            'success': False,
            'message': 'Database error during reconciliation',
            'error': str(e)
        }
        return jsonify(response) if is_ajax else (
            flash(response['message'], 'error'),
            redirect(url_for('view_order', order_id=order_id))
        )
    except Exception as e:
        logger.error(f"Unexpected error in reconcile_order: {str(e)}", exc_info=True)
        conn.rollback()
        response = {
            'success': False,
            'message': 'An unexpected error occurred',
            'error': str(e)
        }
        return jsonify(response) if is_ajax else (
            flash(response['message'], 'error'),
            redirect(url_for('view_order', order_id=order_id))
        )


@app.route('/orders/<int:order_id>', methods=['GET', 'POST'])
@login_required
@requires_permission('orders')
def view_order(order_id):
    """View and modify order details with proper product selection and promotions"""
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Fetch order details
                cursor.execute("""
                    SELECT o.*, ot.name as outlet_name, ot.phone as outlet_phone, 
                           ot.email as outlet_email, u.first_name, u.last_name, 
                           w.warehouse_name, o.status as order_status
                    FROM orders o
                    JOIN outlets ot ON o.outlet_id = ot.outlet_id
                    JOIN users u ON o.user_id = u.user_id
                    LEFT JOIN warehouses w ON u.warehouse_id = w.warehouse_id
                    WHERE o.order_id = %s
                """, (order_id,))
                order = cursor.fetchone()
                
                if not order:
                    flash("Order not found", "error")
                    return redirect(url_for('orders_dashboard'))

                # Get warehouse inventory
                warehouse_id = session.get('warehouse_id')
                available_products = []
                if warehouse_id:
                    cursor.execute("""
                        SELECT p.product_id, p.name, p.sku_code, p.pieces_per_case,
                               p.price_no_tax, p.price_inc, p.is_taxable, i.total_pieces
                        FROM products p
                        JOIN inventory i ON p.product_id = i.product_id
                        WHERE i.warehouse_id = %s AND i.total_pieces > 0
                        ORDER BY p.name
                    """, (warehouse_id,))
                    available_products = cursor.fetchall()

                # Initialize form with dynamic product choices
                form = OrderForm()
                form.outlet_id.data = order['outlet_id']
                
                # Set outlet choices
                cursor.execute("SELECT outlet_id, name FROM outlets WHERE status = 'Approved' ORDER BY name")
                form.outlet_id.choices = [(row['outlet_id'], row['name']) for row in cursor.fetchall()]
                
                # Set product choices for form items with stock information
                product_choices = [(p['product_id'], f"{p['name']} (SKU: {p['sku_code']}, Stock: {p['total_pieces']})") 
                                 for p in available_products]
                for item in form.items:
                    item.form.product_id.choices = product_choices

                # Handle POST requests
                if request.method == 'POST':
                    action = request.form.get('action')
                    
                    if action == 'delete_item':
                        item_id = request.form.get('item_id', type=int)
                        if item_id:
                            cursor.execute("""
                                DELETE FROM order_items 
                                WHERE parent_order_item_id = %s AND order_id = %s
                            """, (item_id, order_id))
                            cursor.execute("""
                                DELETE FROM order_items 
                                WHERE order_item_id = %s AND order_id = %s
                            """, (item_id, order_id))
                            conn.commit()
                            flash("Item removed successfully", "success")
                            return redirect(url_for('view_order', order_id=order_id))
                    
                    if form.validate_on_submit():
                        # Fetch outlet_type_id for the order's outlet
                        cursor.execute("SELECT outlet_type_id FROM outlets WHERE outlet_id = %s", (order['outlet_id'],))
                        outlet = cursor.fetchone()
                        outlet_type_id = outlet['outlet_type_id'] if outlet else None

                        for item in form.items.data:
                            product_id = item['product_id']
                            ctns = item['ctns'] or 0
                            dzns = item['dzns'] or 0
                            pcs = item['pcs'] or 0
                            
                            product = next((p for p in available_products if p['product_id'] == product_id), None)
                            if not product:
                                flash(f"Product ID {product_id} not found", "error")
                                continue
                                
                            pieces_per_case = product['pieces_per_case'] or 1
                            total_pieces = (int(ctns) * pieces_per_case) + (int(dzns) * 12) + int(pcs)
                            
                            if total_pieces <= 0:
                                flash("Quantity must be greater than zero", "error")
                                continue
                                
                            if product['total_pieces'] < total_pieces:
                                flash(f"Insufficient stock for {product['name']}", "error")
                                continue
                            
                            # Calculate pricing
                            unit_price = Decimal(product['price_no_tax']) / Decimal(pieces_per_case)
                            amount_excl_vat = unit_price * total_pieces
                            vat_amount = amount_excl_vat * Decimal(VAT_RATE) if product['is_taxable'] else Decimal('0')
                            total_amount = amount_excl_vat + vat_amount
                            
                            # Insert order item
                            cursor.execute("""
                                INSERT INTO order_items (
                                    order_id, product_id, ctns, dzns, pcs, total_pieces,
                                    unit_price, amount_excl_vat, vat_amount, total_amount,
                                    is_free_item
                                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                            """, (
                                order_id, product_id, ctns, dzns, pcs, total_pieces,
                                float(unit_price), float(amount_excl_vat), 
                                float(vat_amount), float(total_amount), False
                            ))
                            new_item_id = cursor.lastrowid
                            
                            # Apply promotions with outlet_type_id
                            apply_promotions(cursor, order_id, new_item_id, product_id, total_pieces, outlet_type_id)
                        
                        # Update order totals after adding items
                        update_order_totals(cursor, order_id)
                        
                        conn.commit()
                        flash("Items added successfully", "success")
                        return redirect(url_for('view_order', order_id=order_id))
                        
                        

                # Fetch order items
                cursor.execute("""
                    SELECT oi.*, p.name as product_name, p.sku_code, p.brand, p.size,
                           p.pieces_per_case, p.price_no_tax, p.price_inc, p.is_taxable,
                           pr.promotion_id, pr.discount_type, pr.name as promotion_name
                    FROM order_items oi
                    JOIN products p ON oi.product_id = p.product_id
                    LEFT JOIN promotions pr ON oi.promotion_id = pr.promotion_id
                    WHERE oi.order_id = %s
                    ORDER BY oi.is_free_item ASC, oi.order_item_id ASC
                """, (order_id,))
                order_items = cursor.fetchall()

                # Get only promotions that were applied to this order
                cursor.execute("""
                    SELECT DISTINCT p.*, pr.name as product_name, 
                           fpr.name as free_product_name, fpr.sku_code as free_sku_code
                    FROM promotions p
                    JOIN order_items oi ON p.promotion_id = oi.promotion_id
                    LEFT JOIN products pr ON p.product_id = pr.product_id
                    LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                    WHERE oi.order_id = %s
                    ORDER BY p.priority DESC
                """, (order_id,))
                applied_promotions = cursor.fetchall()

                # Organize items and calculate totals
                main_items = []
                free_items = []
                free_items_total = Decimal('0')

                for item in order_items:
                    pieces_per_case = item['pieces_per_case'] or 1
                    unit_price = round(Decimal(str(item['price_no_tax'])) / Decimal(str(pieces_per_case)), 2)
                    effective_vat_rate = Decimal(VAT_RATE) if item['is_taxable'] else Decimal('0')
                    total_pieces = Decimal(str(item['total_pieces']))
                    amount_excl_vat = round(total_pieces * unit_price, 2)
                    discount_amount = Decimal(str(item['discount_amount'] or 0))
                    amount_after_discount = round(amount_excl_vat - discount_amount, 2)
                    vat_amount = round(amount_after_discount * effective_vat_rate, 2)
                    total_amount = round(amount_after_discount + vat_amount, 2)

                    item_data = {
                        'order_item_id': item['order_item_id'],
                        'product_id': item['product_id'],
                        'product_name': item['product_name'],
                        'sku_code': item['sku_code'],
                        'brand': item['brand'],
                        'size': item['size'],
                        'ctns': item['ctns'],
                        'dzns': item['dzns'],
                        'pcs': item['pcs'],
                        'total_pieces': float(total_pieces),
                        'unit_price': float(unit_price),
                        'price_inc': float(item['price_inc']),
                        'amount_excl_vat': float(amount_excl_vat),
                        'discount_amount': float(discount_amount),
                        'amount_after_discount': float(amount_after_discount),
                        'vat_amount': float(vat_amount),
                        'total_amount': float(total_amount),
                        'is_taxable': item['is_taxable'],
                        'is_free_item': item['is_free_item'],
                        'parent_order_item_id': item['parent_order_item_id'],
                        'promotion_id': item['promotion_id'],
                        'promotion_name': item.get('promotion_name'),
                        'discount_type': item.get('discount_type')
                    }

                    if item['is_free_item']:
                        free_items.append(item_data)
                        free_items_total += amount_excl_vat + vat_amount
                    else:
                        main_items.append(item_data)

                # Prepare order summary
                order_summary = {
                    'order_id': order['order_id'],
                    'outlet_name': order['outlet_name'],
                    'outlet_phone': order['outlet_phone'],
                    'outlet_email': order['outlet_email'],
                    'order_date': order['order_date'],
                    'status': order['order_status'],
                    'seller_name': f"{order['first_name']} {order['last_name']}",
                    'warehouse_name': order['warehouse_name'] or 'N/A',
                    'amount_excl_vat': float(order['amount_excl_vat'] or 0),
                    'vat_amount': float(order['vat_amount'] or 0),
                    'discount_amount': float(order['discount_amount'] or 0),
                    'total_amount': float(order['total_amount'] or 0),
                    'reconciled_at': order['reconciled_at'],
                    'reconciled_by': order['reconciled_by']
                }

                return render_template('order_detail.html',
                    order=order_summary,
                    main_items=main_items,
                    free_items=free_items,
                    free_items_total=float(free_items_total),
                    promotions=applied_promotions,
                    is_closed=(order['order_status'] == 'Closed'),
                    discount_types={
                        'btgtf': 'Buy X Get Y Free',
                        'percentage': 'Percentage Discount',
                        'fixed': 'Fixed Amount Discount',
                        'category': 'Category Discount'
                    },
                    form=form if order['order_status'] == 'Pending' else None,
                    available_products=available_products,
                    now=datetime.now()
                )

    except Error as e:
        logger.error(f"Database error in view_order: {str(e)}", exc_info=True)
        flash("Database error loading order", "error")
        return redirect(url_for('orders_dashboard'))
    except Exception as e:
        logger.error(f"Unexpected error in view_order: {str(e)}", exc_info=True)
        flash("Error loading order details", "error")
        return redirect(url_for('orders_dashboard'))



def apply_promotions(cursor, order_id, order_item_id, product_id, quantity, outlet_type_id):
    try:
        cursor.execute("SELECT category_id FROM products WHERE product_id = %s", (product_id,))
        product = cursor.fetchone()
        category_id = product['category_id'] if product else None

        cursor.execute("""
            SELECT p.*, pr.name as product_name, fpr.name as free_product_name
            FROM promotions p
            LEFT JOIN products pr ON p.product_id = pr.product_id
            LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
            LEFT JOIN promotion_outlet_types pot ON p.promotion_id = pot.promotion_id
            WHERE (
                (p.product_id = %s) OR
                (p.category_id = %s AND p.category_id IS NOT NULL)
            )
            AND (pot.outlet_type_id IS NULL OR pot.outlet_type_id = %s)
            AND p.start_date <= CURDATE()
            AND (end_date IS NULL OR end_date >= CURDATE())
            ORDER BY p.priority DESC
        """, (product_id, category_id, outlet_type_id))
        promotions = cursor.fetchall()
        logger.info(f"Promotions for product_id {product_id}, outlet_type_id {outlet_type_id}: {promotions}")

        for promo in promotions:
            if promo['discount_type'] == 'btgtf':
                apply_btgtf_promotion(cursor, order_id, order_item_id, promo, quantity)
            elif promo['discount_type'] == 'percentage':
                apply_percentage_discount(cursor, order_item_id, promo, quantity)
            elif promo['discount_type'] == 'fixed':
                apply_fixed_discount(cursor, order_item_id, promo, quantity)

    except Error as e:
        logger.error(f"Error applying promotions: {str(e)}")
        raise


def apply_btgtf_promotion(cursor, order_id, parent_item_id, promotion, quantity):
    """Apply Buy X Get Y Free promotion"""
    if quantity < promotion['min_quantity']:
        return
        
    free_quantity = (quantity // promotion['min_quantity']) * promotion['free_quantity']
    if free_quantity <= 0:
        return
        
    # Get free product details
    cursor.execute("""
        SELECT price_no_tax, pieces_per_case, is_taxable 
        FROM products WHERE product_id = %s
    """, (promotion['free_product_id'],))
    product = cursor.fetchone()
    
    if not product:
        return
        
    # Calculate free item pricing (typically 0 value)
    pieces_per_case = product['pieces_per_case'] or 1
    unit_price = 0  # Free items typically have 0 value
    amount_excl_vat = 0
    vat_amount = 0
    total_amount = 0
    
    # Insert free item
    cursor.execute("""
        INSERT INTO order_items (
            order_id, product_id, pcs, total_pieces,
            unit_price, amount_excl_vat, vat_amount, total_amount,
            is_free_item, parent_order_item_id, promotion_id
        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """, (
        order_id, promotion['free_product_id'], free_quantity, free_quantity,
        float(unit_price), float(amount_excl_vat), float(vat_amount), float(total_amount),
        True, parent_item_id, promotion['promotion_id']
    ))


def apply_percentage_discount(cursor, order_item_id, promotion, quantity):
    """Apply percentage discount to order item"""
    discount_amount = (Decimal(str(promotion['discount_percentage'])) / 100) * quantity
    cursor.execute("""
        UPDATE order_items 
        SET discount_amount = %s, promotion_id = %s
        WHERE order_item_id = %s
    """, (float(discount_amount), promotion['promotion_id'], order_item_id))


def apply_fixed_discount(cursor, order_item_id, promotion, quantity):
    """Apply fixed amount discount to order item"""
    cursor.execute("""
        UPDATE order_items 
        SET discount_amount = %s, promotion_id = %s
        WHERE order_item_id = %s
    """, (float(promotion['discount_amount']), promotion['promotion_id'], order_item_id))

def update_order_totals(cursor, order_id):
    """Helper function to recalculate order totals"""
    cursor.execute("""
        SELECT 
            SUM(amount_excl_vat) as amount_excl_vat,
            SUM(vat_amount) as vat_amount,
            SUM(total_amount) as total_amount,
            SUM(discount_amount) as discount_amount
        FROM order_items
        WHERE order_id = %s AND is_free_item = 0
    """, (order_id,))
    totals = cursor.fetchone()
    
    cursor.execute("""
        UPDATE orders
        SET 
            amount_excl_vat = %s,
            vat_amount = %s,
            total_amount = %s,
            discount_amount = %s
        WHERE order_id = %s
    """, (
        totals['amount_excl_vat'] or 0,
        totals['vat_amount'] or 0,
        totals['total_amount'] or 0,
        totals['discount_amount'] or 0,
        order_id
    ))

    
def calculate_discount(product_id, quantity, unit_price):
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT category_id FROM products WHERE product_id = %s
                """, (product_id,))
                product = cursor.fetchone()
                category_id = product['category_id'] if product else None
                
                cursor.execute("""
                    SELECT * FROM promotions
                    WHERE start_date <= CURDATE()
                      AND (end_date IS NULL OR end_date >= CURDATE())
                      AND (
                          product_id = %s OR 
                          (category_id = %s AND category_id IS NOT NULL)
                      )
                    ORDER BY priority DESC
                    LIMIT 1
                """, (product_id, category_id))
                promotion = cursor.fetchone()
                
                if not promotion:
                    return 0, None, []
                
                discount_amount = 0
                free_items = []
                
                if promotion['discount_type'] == 'btgtf':
                    if quantity >= promotion['min_quantity']:
                        free_qty = (quantity // promotion['min_quantity']) * promotion['free_quantity']
                        free_product_id = promotion['free_product_id'] or product_id
                        free_items.append({
                            'product_id': free_product_id,
                            'quantity': free_qty,
                            'unit_price': 0  # Ensure zero financial impact
                        })
                elif promotion['discount_type'] in ['percentage', 'category']:
                    discount_percentage = float(promotion['discount_percentage'] or 0)
                    discount_amount = (unit_price * quantity) * (discount_percentage / 100.0)
                else:  # fixed amount
                    discount_amount = float(promotion['discount_amount'] or 0) * quantity
                
                return discount_amount, promotion['promotion_id'], free_items
                
    except Exception as e:
        logger.error(f"Error calculating discount: {str(e)}")
        return 0, None, []

def update_order_totals(cursor, order_id):
    """Recalculate order totals after item changes"""
    cursor.execute("""
        SELECT 
            SUM(amount_excl_vat) as amount_excl_vat,
            SUM(vat_amount) as vat_amount,
            SUM(total_amount) as total_amount,
            SUM(discount_amount) as discount_amount
        FROM order_items
        WHERE order_id = %s AND is_free_item = 0
    """, (order_id,))
    totals = cursor.fetchone()
    
    cursor.execute("""
        UPDATE orders
        SET 
            amount_excl_vat = %s,
            vat_amount = %s,
            total_amount = %s,
            discount_amount = %s
        WHERE order_id = %s
    """, (
        totals['amount_excl_vat'] or 0,
        totals['vat_amount'] or 0,
        totals['total_amount'] or 0,
        totals['discount_amount'] or 0,
        order_id
    ))
@app.route('/closed_orders')
@login_required
@requires_permission('orders')
def closed_orders():
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Fetch all closed orders
                cursor.execute("""
                    SELECT 
                        o.order_id,
                        o.order_date,
                        o.reconciled_at,
                        o.amount_excl_vat,
                        o.vat_amount,
                        o.discount_amount,
                        o.total_amount,
                        ot.name as outlet_name,
                        ot.phone as outlet_phone,
                        ott.outlet_type_name,
                        CONCAT(u.first_name, ' ', u.last_name) as seller_name
                    FROM orders o
                    JOIN outlets ot ON o.outlet_id = ot.outlet_id
                    LEFT JOIN outlet_types ott ON ot.outlet_type_id = ott.outlet_type_id
                    LEFT JOIN users u ON o.user_id = u.user_id
                    WHERE o.status = 'Closed'
                    ORDER BY o.reconciled_at DESC
                """)
                orders = cursor.fetchall()

                # Fetch order items for each order
                for order in orders:
                    cursor.execute("""
                        SELECT 
                            oi.order_item_id,
                            oi.product_id,
                            p.sku_code,
                            p.name AS product_name,
                            oi.ctns AS ordered_ctns,
                            oi.dzns AS ordered_dzns,
                            oi.pcs AS ordered_pcs,
                            oi.total_pieces AS ordered_total_pieces
                        FROM order_items oi
                        JOIN products p ON oi.product_id = p.product_id
                        WHERE oi.order_id = %s
                    """, (order['order_id'],))
                    order['items'] = cursor.fetchall()

                # Fetch warehouses for the return form
                cursor.execute("""
                    SELECT warehouse_id, warehouse_name
                    FROM warehouses
                    ORDER BY warehouse_name
                """)
                warehouses = cursor.fetchall()

                # Ensure datetime objects are properly handled
                for order in orders:
                    if isinstance(order['order_date'], str):
                        order['order_date'] = datetime.strptime(order['order_date'], '%Y-%m-%d %H:%M:%S')
                    if isinstance(order['reconciled_at'], str):
                        order['reconciled_at'] = datetime.strptime(order['reconciled_at'], '%Y-%m-%d %H:%M:%S')

                return render_template('closed_orders.html', orders=orders, warehouses=warehouses, now=datetime.now())

    except Exception as e:
        app.logger.error(f"Error loading closed orders: {str(e)}", exc_info=True)
        flash("Error loading closed orders", "error")
        return redirect(url_for('orders_dashboard'))

@app.route('/orders/delete/<int:order_id>', methods=['POST'])
@login_required
@requires_permission('orders')
def delete_order(order_id):
    conn = connect_to_db()
    if not conn:
        flash("Database connection failed", "error")
        return redirect(url_for('orders_dashboard'))

    try:
        with conn.cursor(dictionary=True) as cursor:
            # First get all items to restore inventory
            cursor.execute("""
                SELECT product_id, total_pieces 
                FROM order_items 
                WHERE order_id = %s
            """, (order_id,))
            items = cursor.fetchall()
            
            # Restore inventory for each item
            warehouse_id = current_user.warehouse_id
            for item in items:
                cursor.execute("""
                    UPDATE inventory
                    SET total_pieces = total_pieces + %s
                    WHERE product_id = %s AND warehouse_id = %s
                """, (item['total_pieces'], item['product_id'], warehouse_id))
            
            # Now delete the order items
            cursor.execute("DELETE FROM order_items WHERE order_id = %s", (order_id,))
            
            # Finally delete the order
            cursor.execute("DELETE FROM orders WHERE order_id = %s", (order_id,))
            
            conn.commit()
            flash("Order deleted successfully", "success")
            
    except Exception as e:
        conn.rollback()
        logger.error(f"Error deleting order: {str(e)}", exc_info=True)
        flash(f"Error deleting order: {str(e)}", "error")
    finally:
        conn.close()
    
    return redirect(url_for('orders_dashboard'))


@returns_bp.route('/returns', methods=['GET'])
@login_required
@requires_permission('returns')
def rets():
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT 
                        o.order_id,
                        o.order_date,
                        otl.name AS outlet_name,
                        ot.outlet_type_name AS outlet_type_name,
                        u.first_name AS seller_name,
                        o.total_amount
                    FROM orders o
                    LEFT JOIN outlets otl ON o.outlet_id = otl.outlet_id
                    LEFT JOIN outlet_types ot ON otl.outlet_type_id = ot.outlet_type_id
                    LEFT JOIN users u ON o.user_id = u.user_id
                    WHERE o.status = 'Closed'
                    ORDER BY o.order_date DESC
                """)
                orders = cursor.fetchall()

                cursor.execute("""
                    SELECT 
                        r.return_id,
                        r.order_id,
                        ri.order_item_id,
                        p.sku_code,
                        p.name AS product_name,
                        w.warehouse_name AS warehouse_name,
                        ri.ctns,
                        ri.dzns,
                        ri.pcs,
                        ri.total_pieces,
                        ri.reason,
                        u.first_name AS processed_by_name,
                        r.return_date,
                        r.is_inventory_updated,
                        r.returned_subtotal,
                        r.returned_discount,
                        r.returned_vat,
                        r.returned_total
                    FROM returns r
                    JOIN returns_items ri ON r.return_id = ri.return_id
                    JOIN products p ON ri.product_id = p.product_id
                    JOIN warehouses w ON ri.warehouse_id = w.warehouse_id
                    JOIN users u ON r.processed_by = u.user_id
                    ORDER BY r.return_date DESC
                """)
                returns = cursor.fetchall()

        return render_template(
            'returns.html',
            orders=orders,
            returns=returns,
            now=datetime.now()
        )

    except Exception as e:
        app.logger.error(f"Error fetching returns data: {str(e)}", exc_info=True)
        flash('Error fetching returns data', 'error')
        return render_template('returns.html', orders=[], returns=[])

# ------------------------------------------------------------------
# Helpers
# ------------------------------------------------------------------
def _flash(msg, level='error'):
    flash(msg, level)
    return redirect(url_for('returns.rets'))

def _validate_order(cursor, order_id):
    cursor.execute("""
        SELECT order_id, status, order_date
        FROM orders
        WHERE order_id = %s AND status = 'Closed'
    """, (order_id,))
    order = cursor.fetchone()
    if not order:
        return None, _flash(f'Order {order_id} not found or not closed')
    cursor.execute("""
        SELECT COUNT(*) AS return_count
        FROM returns
        WHERE order_id = %s
    """, (order_id,))
    if cursor.fetchone()['return_count']:
        return None, _flash('Order already has a return')
    return order, None

def _warehouse(cursor, uid):
    cursor.execute("""
        SELECT warehouse_id
        FROM users
        WHERE user_id = %s
    """, (uid,))
    wh = cursor.fetchone()
    if not wh:
        return None, _flash('No warehouse assigned to this user')
    return wh['warehouse_id'], None

def _parse_paid(cursor, form):
    idx = {k.split('[')[1].split(']')[0] for k in form if k.startswith('items[')}
    paid = []
    for i in idx:
        total = int(form.get(f'items[{i}].total_pieces', 0))
        if total <= 0:
            continue
        oid = int(form.get(f'items[{i}].order_item_id', 0))
        cursor.execute("""
            SELECT oi.order_item_id,
                   oi.product_id,
                   oi.total_pieces AS ordered,
                   COALESCE((
                       SELECT SUM(ri.total_pieces)
                       FROM returns_items ri
                       JOIN returns r ON r.return_id = ri.return_id
                       WHERE ri.order_item_id = oi.order_item_id
                   ), 0) AS already,
                   oi.unit_price_exc,
                   oi.discount_unit_exc,
                   oi.vat_rate,
                   p.pieces_per_case
            FROM order_items oi
            JOIN products p ON p.product_id = oi.product_id
            WHERE oi.order_item_id = %s
              AND oi.is_free_item = 0
        """, (oid,))
        row = cursor.fetchone()
        if not row or total > (row['ordered'] - row['already']):
            return None, _flash('Return qty exceeds remaining')
        paid.append({
            **row,
            'return_qty': total,
            'reason': form.get(f'items[{i}].reason', '').strip() or 'Return',
            'ctns': int(form.get(f'items[{i}].ctns', 0)),
            'dzns': int(form.get(f'items[{i}].dzns', 0)),
            'pcs': int(form.get(f'items[{i}].pcs', 0)),
        })
    if not paid:
        return None, _flash('No paid items to return')
    return paid, None

def _auto_free(cursor, paid):
    free = []
    for p in paid:
        cursor.execute("""
            SELECT p.min_quantity, p.free_quantity
            FROM promotions p
            JOIN order_item_promotions oip ON oip.promotion_id = p.promotion_id
            WHERE oip.order_item_id = %s
              AND p.discount_type = 'btgtf'
        """, (p['order_item_id'],))
        promo = cursor.fetchone()
        if not promo:
            continue

        orig_paid = p['ordered'] + p['already']
        new_paid  = orig_paid - p['return_qty']
        orig_sets = ceil(orig_paid / promo['min_quantity'])
        new_sets  = ceil(new_paid  / promo['min_quantity'])
        reverse   = max(0, orig_sets * promo['free_quantity'] - new_sets * promo['free_quantity'])
        if reverse <= 0:
            continue

        cursor.execute("""
            SELECT oi.order_item_id,
                   oi.product_id,
                   oi.total_pieces,
                   COALESCE((
                       SELECT SUM(ri.total_pieces)
                       FROM returns_items ri
                       JOIN returns r ON r.return_id = ri.return_id
                       WHERE ri.order_item_id = oi.order_item_id
                   ), 0) AS already_returned
            FROM order_items oi
            WHERE oi.is_free_item = 1
              AND oi.parent_order_item_id = %s
        """, (p['order_item_id'],))
        for fr in cursor.fetchall():
            if reverse <= 0:
                break
            avail = fr['total_pieces'] - fr['already_returned']
            qty   = min(reverse, avail)
            if qty > 0:
                free.append({
                    'order_item_id': fr['order_item_id'],
                    'product_id': fr['product_id'],
                    'return_qty': qty,
                    'reason': 'Auto-return BTGTF',
                    'ctns': 0, 'dzns': 0, 'pcs': qty,
                    'pieces_per_case': p['pieces_per_case'],
                    'unit_price_exc': 0
                })
                reverse -= qty
    return free

def _money(paid):
    sub = disc = vat = Decimal('0')
    for r in paid:
        pieces = Decimal(str(r['return_qty']))
        unit = Decimal(str(r['unit_price_exc']))
        dunit = Decimal(str(r['discount_unit_exc']))
        sub += pieces * (unit - dunit)
        vat += pieces * (unit - dunit) * Decimal(str(r['vat_rate']))
        disc += pieces * dunit
    return round(sub, 2), round(disc, 2), round(vat, 2)

def _record(cursor, order_id, user_id, paid, free, wh_id):
    sub, disc, vat = _money(paid)
    cursor.execute("""
        INSERT INTO returns (order_id, processed_by, return_date,
                            returned_subtotal, returned_discount,
                            returned_vat, returned_total)
        VALUES (%s, %s, %s, %s, %s, %s, %s)
    """, (order_id, user_id, datetime.now(), float(sub), float(disc), float(vat), float(sub + vat)))
    rid = cursor.lastrowid

    for r in paid + free:
        ppc = r['pieces_per_case']
        ctns = r['return_qty'] // ppc
        rem = r['return_qty'] % ppc
        dzns = rem // 12
        pcs = rem % 12

        cursor.execute("""
            INSERT INTO returns_items
                (return_id, order_item_id, product_id, warehouse_id,
                 ctns, dzns, pcs, total_pieces, reason)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
        """, (rid, r.get('order_item_id'), r['product_id'], wh_id,
              ctns, dzns, pcs, r['return_qty'], r['reason']))

        cursor.execute("""
            UPDATE inventory
            SET total_pieces = total_pieces + %s,
                cases = cases + %s,
                dozen = dozen + %s,
                pieces = pieces + %s,
                last_updated = NOW()
            WHERE product_id = %s AND warehouse_id = %s
        """, (r['return_qty'], ctns, dzns, pcs, r['product_id'], wh_id))

        cursor.execute("""
            INSERT INTO stock_transactions
                (product_id, warehouse_id, order_id, quantity,
                 transaction_type, created_by, is_promotional)
            VALUES (%s, %s, %s, %s, 'return', %s, %s)
        """, (r['product_id'], wh_id, order_id,
              r['return_qty'], user_id,
              1 if r['unit_price_exc'] == 0 else 0))
    return rid

# ------------------------------------------------------------------
# Route
# ------------------------------------------------------------------
@returns_bp.route('/create_return/<int:order_id>', methods=['GET', 'POST'])
@login_required
@requires_permission('returns')
def create_return(order_id):
    conn = connect_to_db()
    try:
        with conn.cursor(dictionary=True) as cur:
            order, err = _validate_order(cur, order_id)
            if err:
                return err

            wh_id, err = _warehouse(cur, current_user.id)
            if err:
                return err

            if request.method == 'POST':
                paid, err = _parse_paid(cur, request.form)
                if err:
                    conn.rollback()
                    return err

                free = _auto_free(cur, paid)
                app.logger.info("Return: paid=%d free=%d", len(paid), len(free))
                _record(cur, order_id, current_user.id, paid, free, wh_id)
                conn.commit()
                flash('Return processed – inventory updated', 'success')
                return redirect(url_for('returns.rets'))

            # GET ----------------------------------------------------
            # 1. Paid items
            cur.execute("""
                SELECT oi.order_item_id,
                       oi.product_id,
                       p.name AS product_name,
                       p.sku_code,
                       oi.ctns, oi.dzns, oi.pcs,
                       oi.total_pieces,
                       0 AS is_free_item,
                       p.pieces_per_case,
                       COALESCE((
                           SELECT SUM(ri.total_pieces)
                           FROM returns_items ri
                           JOIN returns r ON r.return_id = ri.return_id
                           WHERE ri.order_item_id = oi.order_item_id
                       ), 0) AS already_returned
                FROM order_items oi
                JOIN products p ON p.product_id = oi.product_id
                WHERE oi.order_id = %s
                  AND oi.is_free_item = 0
                ORDER BY oi.order_item_id ASC
            """, (order_id,))
            paid_items = cur.fetchall()

            # 2. Auto free items
            paid_returns_list = [
                {**row, 'ordered': row['total_pieces'], 'already': row['already_returned']}
                for row in paid_items
            ]
            free_returns = _auto_free(cur, paid_returns_list)

            # 3. Decorate free rows
            for free in free_returns:
                cur.execute("SELECT sku_code, name FROM products WHERE product_id = %s", (free['product_id'],))
                prod = cur.fetchone()
                free.update({
                    'sku_code': prod['sku_code'] or '',
                    'product_name': prod['name'] or 'Free Item',
                    'ctns': 0,
                    'dzns': 0,
                    'pcs': free['return_qty']
                })

            return render_template(
                'create_return.html',
                order={'order_id': order_id, 'order_date': order['order_date']},
                order_items=paid_items,
                free_returns=free_returns,
                warehouse={'warehouse_id': wh_id, 'warehouse_name': None}
            )
    except Exception as e:
        app.logger.error("Return error %s: %s", order_id, e, exc_info=True)
        flash('Return failed', 'error')
        conn.rollback()
    finally:
        conn.close()
    return redirect(url_for('returns.rets'))

@returns_bp.route('/returns_report', methods=['GET'])
@login_required
@requires_permission('returns')
def returns_report():
    export_format = request.args.get('export')
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT 
                        r.order_id,
                        r.return_id,
                        r.session_id,
                        o.order_date,
                        otl.name AS outlet_name,
                        SUM(oi.total_amount) AS return_amount
                    FROM returns r
                    JOIN returns_items ri ON r.return_id = ri.return_id
                    JOIN orders o ON r.order_id = o.order_id
                    JOIN order_items oi ON ri.order_item_id = oi.order_item_id
                    JOIN outlets otl ON o.outlet_id = otl.outlet_id
                    WHERE ri.total_pieces > 0
                    GROUP BY r.order_id, r.return_id, r.session_id, o.order_date, otl.name
                    ORDER BY r.order_id, r.session_id, r.return_date
                """)
                returns = cursor.fetchall()

        if export_format == 'csv':
            output = StringIO()
            writer = csv.writer(output)
            writer.writerow([
                'Order ID', 'Return ID', 'Session ID', 'Order Date', 'Outlet Name', 'Return Amount'
            ])
            for return_item in returns:
                writer.writerow([
                    return_item['order_id'],
                    return_item['return_id'],
                    return_item['session_id'],
                    return_item['order_date'].strftime('%Y-%m-%d'),
                    return_item['outlet_name'],
                    f"KES {float(return_item['return_amount']):,.2f}"
                ])
            output.seek(0)
            return Response(
                output.getvalue(),
                mimetype='text/csv',
                headers={'Content-Disposition': f'attachment; filename=returns_report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'}
            )

        return render_template(
            'returns_report.html',
            returns=returns,
            now=datetime.now()
        )

    except Exception as e:
        app.logger.error(f"Error fetching returns report: {str(e)}", exc_info=True)
        flash('Error fetching returns report', 'error')
        return render_template('returns_report.html', returns=[])


@returns_bp.route('/returns/previous/<int:order_id>', methods=['GET'])
@login_required
@requires_permission('returns')
def get_previous_returns(order_id):
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT 
                        ri.order_item_id,
                        SUM(ri.total_pieces) AS total_pieces
                    FROM returns r
                    JOIN returns_items ri ON r.return_id = ri.return_id
                    WHERE r.order_id = %s
                    GROUP BY ri.order_item_id
                """, (order_id,))
                previous_returns = cursor.fetchall()
                
                return jsonify({
                    'success': True,
                    'data': previous_returns
                })

    except Exception as e:
        app.logger.error(f"Error fetching previous returns for order {order_id}: {str(e)}", exc_info=True)
        return jsonify({
            'success': False,
            'error': 'Error fetching previous returns'
        }), 500


@returns_bp.route('/view/<int:order_id>', methods=['GET'])
@login_required
@requires_permission('returns')
def view_returns(order_id):
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Fetch order details
                cursor.execute("""
                    SELECT 
                        o.order_id,
                        o.order_date,
                        o.status,
                        otl.name AS outlet_name,
                        ot.outlet_type_name AS outlet_type,
                        u.first_name AS seller_name,
                        o.total_amount,
                        o.amount_excl_vat,
                        o.vat_amount,
                        o.discount_amount
                    FROM orders o
                    LEFT JOIN outlets otl ON o.outlet_id = otl.outlet_id
                    LEFT JOIN outlet_types ot ON otl.outlet_type_id = ot.outlet_type_id
                    LEFT JOIN users u ON o.user_id = u.user_id
                    WHERE o.order_id = %s
                """, (order_id,))
                order = cursor.fetchone()

                if not order:
                    flash('Order not found', 'error')
                    return redirect(url_for('returns.rets'))

                # Fetch all returns for this order
                cursor.execute("""
                    SELECT 
                        r.return_id,
                        r.return_date,
                        u.first_name AS processed_by,
                        r.returned_subtotal,
                        r.returned_discount,
                        r.returned_vat,
                        r.returned_total,
                        r.is_inventory_updated,
                        r.inventory_updated_at
                    FROM returns r
                    JOIN users u ON r.processed_by = u.user_id
                    WHERE r.order_id = %s
                    ORDER BY r.return_date DESC
                """, (order_id,))
                return_records = cursor.fetchall()

                # Fetch all returned items for each return
                for return_record in return_records:
                    cursor.execute("""
                        SELECT 
                            ri.return_item_id,
                            ri.order_item_id,
                            ri.product_id,
                            p.sku_code,
                            p.name AS product_name,
                            w.warehouse_name,
                            ri.ctns,
                            ri.dzns,
                            ri.pcs,
                            ri.total_pieces,
                            ri.reason,
                            oi.unit_price,
                            oi.amount_excl_vat,
                            oi.vat_amount,
                            oi.total_amount,
                            oi.is_free_item,
                            oi.promotion_id
                        FROM returns_items ri
                        JOIN products p ON ri.product_id = p.product_id
                        JOIN warehouses w ON ri.warehouse_id = w.warehouse_id
                        LEFT JOIN order_items oi ON ri.order_item_id = oi.order_item_id
                        WHERE ri.return_id = %s
                        ORDER BY ri.return_item_id
                    """, (return_record['return_id'],))
                    return_record['return_items'] = cursor.fetchall()

                # Fetch original order items for comparison
                cursor.execute("""
                    SELECT 
                        oi.order_item_id,
                        oi.product_id,
                        p.sku_code,
                        p.name AS product_name,
                        oi.ctns,
                        oi.dzns,
                        oi.pcs,
                        oi.total_pieces,
                        oi.unit_price,
                        oi.amount_excl_vat,
                        oi.vat_amount,
                        oi.discount_amount,
                        oi.total_amount,
                        oi.is_free_item,
                        oi.promotion_id,
                        COALESCE((
                            SELECT SUM(ri.total_pieces) 
                            FROM returns_items ri 
                            JOIN returns r ON ri.return_id = r.return_id
                            WHERE ri.order_item_id = oi.order_item_id
                        ), 0) AS returned_quantity
                    FROM order_items oi
                    JOIN products p ON oi.product_id = p.product_id
                    WHERE oi.order_id = %s
                    ORDER BY oi.order_item_id
                """, (order_id,))
                order_items = cursor.fetchall()

        return render_template(
            'view_returns.html',
            order=order,
            return_records=return_records,  # Changed from 'returns' to avoid conflict
            order_items=order_items,
            now=datetime.now()
        )

    except Exception as e:
        app.logger.error(f"Error fetching returns for order {order_id}: {str(e)}", exc_info=True)
        flash('Error fetching return details', 'error')
        return redirect(url_for('returns.rets'))

@returns_bp.route('/returns_report_export', methods=['GET'])
@login_required
@requires_permission('returns')
def returns_report_export():
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT 
                        r.return_id,
                        r.order_id,
                        o.order_date,
                        otl.name AS outlet_name,
                        r.product_id,
                        p.name AS product_name,
                        r.warehouse_id,
                        w.warehouse_name AS warehouse_name,
                        r.return_date,
                        r.ctns,
                        r.dzns,
                        r.pcs,
                        r.total_pieces,
                        oi.unit_price,
                        (r.total_pieces * oi.unit_price) AS order_item_total,
                        u.first_name AS processed_by_name,
                        r.reason,
                        r.is_inventory_updated,
                        r.inventory_updated_at,
                        r.returned_subtotal,
                        r.returned_discount,
                        r.returned_vat,
                        r.returned_total
                    FROM returns r
                    JOIN orders o ON r.order_id = o.order_id
                    JOIN order_items oi ON r.order_item_id = oi.order_item_id
                    JOIN products p ON r.product_id = p.product_id
                    JOIN warehouses w ON r.warehouse_id = w.warehouse_id
                    JOIN users u ON r.processed_by = u.user_id
                    ORDER BY r.return_date DESC
                """)
                returns = cursor.fetchall()

        output = StringIO()
        writer = csv.DictWriter(output, fieldnames=[
            'return_id', 'order_id', 'order_date', 'outlet_name', 'product_id', 'product_name',
            'warehouse_id', 'warehouse_name', 'return_date', 'ctns', 'dzns', 'pcs', 'total_pieces',
            'unit_price', 'order_item_total', 'processed_by_name', 'reason', 'is_inventory_updated',
            'inventory_updated_at', 'returned_subtotal', 'returned_discount', 'returned_vat', 'returned_total'
        ])
        writer.writeheader()
        
        formatted_returns = []
        for return_item in returns:
            formatted_item = return_item.copy()
            formatted_item['order_date'] = return_item['order_date'].strftime('%Y-%m-%d')
            formatted_item['return_date'] = return_item['return_date'].strftime('%Y-%m-%d %H:%M:%S')
            formatted_item['unit_price'] = f"KES {float(return_item['unit_price']):,.2f}"
            formatted_item['order_item_total'] = f"KES {float(return_item['order_item_total']):,.2f}"
            formatted_item['returned_subtotal'] = f"KES {float(return_item['returned_subtotal']):,.2f}"
            formatted_item['returned_discount'] = f"KES {float(return_item['returned_discount']):,.2f}"
            formatted_item['returned_vat'] = f"KES {float(return_item['returned_vat']):,.2f}"
            formatted_item['returned_total'] = f"KES {float(return_item['returned_total']):,.2f}"
            formatted_item['inventory_updated_at'] = (
                return_item['inventory_updated_at'].strftime('%Y-%m-%d %H:%M:%S')
                if return_item['inventory_updated_at'] else ''
            )
            formatted_returns.append(formatted_item)
        
        writer.writerows(formatted_returns)
        output.seek(0)
        
        return Response(
            output.getvalue(),
            mimetype='text/csv',
            headers={'Content-Disposition': f'attachment; filename=returns_report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'}
        )

    except Exception as e:
        app.logger.error(f"Error exporting returns report: {str(e)}", exc_info=True)
        flash('Error exporting report', 'error')
        return redirect(url_for('returns.returns_report'))

@app.route('/order_items/<int:order_id>', methods=['GET'])
@login_required
@requires_permission('orders')
def get_order_items(order_id):
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Verify order exists and is closed
                cursor.execute("""
                    SELECT order_id, status 
                    FROM orders 
                    WHERE order_id = %s AND status = 'Closed'
                """, (order_id,))
                order = cursor.fetchone()
                if not order:
                    return jsonify({'error': 'Order not found or not closed'}), 404

                # Fetch order items with is_free_item and promotion_id
                cursor.execute("""
                    SELECT 
                        oi.order_id,
                        oi.order_item_id,
                        p.sku_code,
                        p.name AS product_name,
                        oi.ctns AS ordered_ctns,
                        oi.dzns AS ordered_dzns,
                        oi.pcs AS ordered_pcs,
                        oi.total_pieces AS ordered_total_pieces,
                        oi.is_free_item,
                        oi.promotion_id,
                        p.pieces_per_case
                    FROM order_items oi
                    JOIN products p ON oi.product_id = p.product_id
                    WHERE oi.order_id = %s
                """, (order_id,))
                order_items = cursor.fetchall()

                return jsonify({'order_items': order_items})

    except Exception as e:
        app.logger.error(f"Error fetching order items for order {order_id}: {str(e)}", exc_info=True)
        return jsonify({'error': 'Error fetching order items'}), 500

   
def get_promotion_free_items(promotion_id):
    """Get free items associated with a BTGTF promotion"""
    with connect_to_db() as conn:
        with conn.cursor(dictionary=True) as cursor:
            cursor.execute("""
                SELECT pf.free_product_id, p.name as product_name, 
                       pf.free_quantity, p.pieces_per_case
                FROM promotion_free_items pf
                JOIN products p ON pf.free_product_id = p.product_id
                WHERE pf.promotion_id = %s
            """, (promotion_id,))
            return cursor.fetchall()

def calculate_promotion_adjustment(order_item, return_quantity):
    """Calculate promotion-related adjustments for a return"""
    adjustments = {
        'discount_reversed': Decimal('0'),
        'free_items_to_return': []
    }
    
    if not order_item['promotion_id']:
        return adjustments
    
    original_pieces = Decimal(str(order_item['total_pieces']))
    return_pieces = Decimal(str(return_quantity))
    
    # Proportional discount reversal
    if order_item['discount_amount']:
        original_discount = Decimal(str(order_item['discount_amount']))
        adjustments['discount_reversed'] = (original_discount * (return_pieces / original_pieces)).quantize(Decimal('.01'))
    
    # Handle BTGTF free items
    if order_item['discount_type'] == 'btgtf' and not order_item['is_free_item']:
        free_items = get_promotion_free_items(order_item['promotion_id'])
        purchase_qty_per_set = Decimal(str(order_item['promotion_threshold']))
        sets_returned = return_pieces // purchase_qty_per_set
        
        for free_item in free_items:
            free_qty = sets_returned * Decimal(str(free_item['free_quantity']))
            if free_qty > 0:
                adjustments['free_items_to_return'].append({
                    'product_id': free_item['free_product_id'],
                    'quantity': int(free_qty),
                    'unit_price': Decimal(str(order_item['unit_price'])),
                    'promotion_id': order_item['promotion_id']
                })
    
    return adjustments


@app.route('/get_product_details/<int:product_id>')
@login_required
def get_product_details(product_id):
    """Fetch price, promotions, and stock for a product (JSON)."""
    warehouse_id = session.get('warehouse_id')
    if not warehouse_id:
        return jsonify({'error': 'Warehouse not selected'}), 400

    with connect_to_db() as conn:
        with conn.cursor(dictionary=True) as cursor:
            cursor.execute("""
                SELECT 
                    p.name,
                    p.price_inc AS unit_price,
                    p.pieces_per_case,
                    i.total_pieces AS available_stock,
                    (SELECT GROUP_CONCAT(pr.name SEPARATOR ', ')
                     FROM promotions pr
                     WHERE pr.product_id = p.product_id
                       AND pr.start_date <= CURDATE()
                       AND (pr.end_date IS NULL OR pr.end_date >= CURDATE())
                    ) AS active_promotions
                FROM products p
                JOIN inventory i ON p.product_id = i.product_id
                WHERE p.product_id = %s AND i.warehouse_id = %s
            """, (product_id, warehouse_id))
            product = cursor.fetchone()

    if not product:
        return jsonify({'error': 'Product not found'}), 404

    return jsonify(product)

@app.route('/get_product_choices')
@login_required
@requires_permission('orders')
def get_product_choices():
    conn = None
    cursor = None
    try:
        conn = connect_to_db()
        if not conn:
            return jsonify({'error': 'Database connection failed'}), 500
            
        cursor = conn.cursor()
        cursor.execute("""
            SELECT product_id, CONCAT(name, ' (', brand, ')') as display_name 
            FROM products 
            ORDER BY brand, name
        """)
        products = cursor.fetchall()
        return jsonify(products)
        
    except Error as e:
        logger.error(f"Error fetching product choices: {str(e)}")
        return jsonify({'error': str(e)}), 500
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()

@app.route('/get_rep_outlets/<int:rep_id>')
@login_required
@requires_permission('settings')
def get_rep_outlets(rep_id):
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Verify rep_id is a valid sales rep
                cursor.execute("""
                    SELECT user_id 
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    WHERE u.user_id = %s AND r.role_name = 'sales_rep'
                """, (rep_id,))
                if not cursor.fetchone():
                    logger.error(f"Invalid sales rep ID: {rep_id}")
                    return jsonify({'error': 'Invalid sales representative ID'}), 400

                # Fetch outlets assigned to the rep
                cursor.execute("""
                    SELECT outlet_id, name 
                    FROM outlets 
                    WHERE rep_id = %s AND status = 'Approved'
                    ORDER BY name
                """, (rep_id,))
                outlets = cursor.fetchall()
                return jsonify(outlets)
    except Error as e:
        logger.error(f"Database error fetching outlets for rep {rep_id}: {str(e)}")
        return jsonify({'error': f"Database error: {str(e)}"}), 500
    except Exception as e:
        logger.error(f"Unexpected error fetching outlets for rep {rep_id}: {str(e)}")
        return jsonify({'error': f"Unexpected error: {str(e)}"}), 500

@app.route('/get_product_price', methods=['POST'])
@login_required
@requires_permission('orders')
def get_product_price():
    product_id = request.json.get('product_id')
    warehouse_id = session.get('warehouse_id')
    try:
        with connect_to_db() as conn:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("""
                SELECT unit_price
                FROM price_lists
                WHERE product_id = %s
                  AND effective_date <= CURDATE()
                  AND (expiry_date IS NULL OR expiry_date >= CURDATE())
                  AND (warehouse_id = %s OR warehouse_id IS NULL)
                ORDER BY effective_date DESC LIMIT 1
            """, (product_id, warehouse_id))
            product = cursor.fetchone()
            if product:
                return jsonify({'unit_price': float(product['unit_price'])})
            return jsonify({'error': 'Product not found or no active price'}), 404
    except Error as e:
        logger.error(f"Error fetching product price: {e}")
        return jsonify({'error': 'Database error'}), 500




@stock_bp.route('/stock_transfer', methods=['GET', 'POST'])
@login_required
@requires_permission('stocks')
def stock_transfer():
    try:
        with connect_to_db() as conn:
            cursor = conn.cursor(dictionary=True)
            
            # Get all products with their current inventory
            cursor.execute("""
                SELECT 
                    p.product_id, 
                    p.name, 
                    p.brand, 
                    p.pieces_per_case,
                    COALESCE(i.cases, 0) as cases,
                    COALESCE(i.dozen, 0) as dozen,
                    COALESCE(i.pieces, 0) as pieces,
                    (COALESCE(i.cases, 0) * p.pieces_per_case) + 
                    (COALESCE(i.dozen, 0) * 12) + 
                    COALESCE(i.pieces, 0) as total_pieces,
                    w.warehouse_name
                FROM products p
                LEFT JOIN inventory i ON p.product_id = i.product_id
                LEFT JOIN warehouses w ON i.warehouse_id = w.warehouse_id
                ORDER BY p.name
            """)
            products = cursor.fetchall()
            
            # Get all warehouses
            cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses ORDER BY warehouse_name")
            warehouses = cursor.fetchall()
            
            # Initialize variables
            source_warehouse_id = None
            source_warehouse_name = ''
            destination_warehouse_id = None
            form_data = {}
            inventory_data = {}
            
            # Set default source warehouse for non-admin users
            if current_user.role_id != 1:  # Non-admin
                source_warehouse_id = current_user.warehouse_id
                cursor.execute("""
                    SELECT warehouse_name FROM warehouses 
                    WHERE warehouse_id = %s
                """, (source_warehouse_id,))
                result = cursor.fetchone()
                if result:
                    source_warehouse_name = result['warehouse_name']
            
            # Handle form submission
            if request.method == 'POST':
                source_warehouse_id = request.form.get('source_warehouse_id', type=int) or source_warehouse_id
                destination_warehouse_id = request.form.get('destination_warehouse_id', type=int)
                comment = request.form.get('comment', '').strip()
                
                # Validate warehouses
                if not source_warehouse_id or not destination_warehouse_id:
                    flash('Please select both source and destination warehouses', 'error')
                elif source_warehouse_id == destination_warehouse_id:
                    flash('Source and destination warehouses must be different', 'error')
                else:
                    # Get inventory for source warehouse
                    cursor.execute("""
                        SELECT 
                            product_id,
                            cases,
                            dozen,
                            pieces,
                            (cases * (SELECT pieces_per_case FROM products WHERE product_id = inventory.product_id)) + 
                            (dozen * 12) + pieces as total_pieces
                        FROM inventory 
                        WHERE warehouse_id = %s
                    """, (source_warehouse_id,))
                    
                    inventory_data = {
                        row['product_id']: {
                            'cases': row['cases'],
                            'dozen': row['dozen'],
                            'pieces': row['pieces'],
                            'total_pieces': row['total_pieces']
                        }
                        for row in cursor.fetchall()
                    }
                    
                    # Process transfer
                    transfer_items = []
                    any_transferred = False
                    
                    for product in products:
                        product_id = product['product_id']
                        cases = request.form.get(f'ctns_{product_id}', type=int, default=0)
                        dozen = request.form.get(f'dzns_{product_id}', type=int, default=0)
                        pieces = request.form.get(f'pcs_{product_id}', type=int, default=0)
                        
                        if cases == 0 and dozen == 0 and pieces == 0:
                            continue
                            
                        # Store form data for repopulation
                        form_data[product_id] = {
                            'ctns': cases,
                            'dzns': dozen,
                            'pcs': pieces
                        }
                        
                        # Validate quantities against available stock
                        available = inventory_data.get(product_id, {})
                        if (cases > available.get('cases', 0) or 
                            dozen > available.get('dozen', 0) or 
                            pieces > available.get('pieces', 0)):
                            flash(f'Insufficient stock for {product["name"]}', 'error')
                            continue
                            
                        total_pieces = (cases * product['pieces_per_case']) + (dozen * 12) + pieces
                        if total_pieces <= 0:
                            continue
                            
                        transfer_items.append({
                            'product_id': product_id,
                            'cases': cases,
                            'dozen': dozen,
                            'pieces': pieces,
                            'total_pieces': total_pieces
                        })
                        any_transferred = True
                    
                    if any_transferred:
                        try:
                            # Create transfer record
                            cursor.execute("""
                                INSERT INTO stock_transfers 
                                (source_warehouse_id, destination_warehouse_id, comment, created_by)
                                VALUES (%s, %s, %s, %s)
                            """, (source_warehouse_id, destination_warehouse_id, comment or None, current_user.id))
                            transfer_id = cursor.lastrowid
                            
                            # Process each transfer item
                            for item in transfer_items:
                                # Add to destination warehouse
                                cursor.execute("""
                                    INSERT INTO inventory 
                                    (product_id, warehouse_id, cases, dozen, pieces)
                                    VALUES (%s, %s, %s, %s, %s)
                                    ON DUPLICATE KEY UPDATE
                                        cases = cases + VALUES(cases),
                                        dozen = dozen + VALUES(dozen),
                                        pieces = pieces + VALUES(pieces)
                                """, (
                                    item['product_id'],
                                    destination_warehouse_id,
                                    item['cases'],
                                    item['dozen'],
                                    item['pieces']
                                ))
                                
                                # Subtract from source warehouse
                                cursor.execute("""
                                    UPDATE inventory 
                                    SET 
                                        cases = cases - %s,
                                        dozen = dozen - %s,
                                        pieces = pieces - %s
                                    WHERE product_id = %s AND warehouse_id = %s
                                """, (
                                    item['cases'],
                                    item['dozen'],
                                    item['pieces'],
                                    item['product_id'],
                                    source_warehouse_id
                                ))
                                
                                # Record transfer items
                                cursor.execute("""
                                    INSERT INTO stock_transfer_items
                                    (transfer_id, product_id, cases, dozen, pieces)
                                    VALUES (%s, %s, %s, %s, %s)
                                """, (
                                    transfer_id,
                                    item['product_id'],
                                    item['cases'],
                                    item['dozen'],
                                    item['pieces']
                                ))
                            
                            conn.commit()
                            flash('Stock transferred successfully!', 'success')
                            return redirect(url_for('stock.stock_transfer'))
                            
                        except Error as e:
                            conn.rollback()
                            flash(f'Database error during transfer: {str(e)}', 'error')
                            logger.error(f"Stock transfer error: {str(e)}")
                    
                    else:
                        flash('No valid stock quantities provided for transfer', 'warning')
            
            # For GET requests or failed POSTs, get current inventory
            if source_warehouse_id:
                cursor.execute("""
                    SELECT 
                        product_id,
                        cases,
                        dozen,
                        pieces,
                        (cases * (SELECT pieces_per_case FROM products WHERE product_id = inventory.product_id)) + 
                        (dozen * 12) + pieces as total_pieces
                    FROM inventory 
                    WHERE warehouse_id = %s
                """, (source_warehouse_id,))
                
                inventory_data = {
                    row['product_id']: {
                        'cases': row['cases'],
                        'dozen': row['dozen'],
                        'pieces': row['pieces'],
                        'total_pieces': row['total_pieces']
                    }
                    for row in cursor.fetchall()
                }
            
            # Get warehouse name for display
            if source_warehouse_id and not source_warehouse_name:
                cursor.execute("""
                    SELECT warehouse_name FROM warehouses 
                    WHERE warehouse_id = %s
                """, (source_warehouse_id,))
                result = cursor.fetchone()
                if result:
                    source_warehouse_name = result['warehouse_name']
            
            return render_template('stock_transfer.html',
                                products=products,
                                warehouses=warehouses,
                                inventory_data=inventory_data,
                                source_warehouse_id=source_warehouse_id,
                                source_warehouse=source_warehouse_name,
                                destination_warehouse_id=destination_warehouse_id,
                                form_data=form_data)
    
    except Error as e:
        logger.error(f"Database error in stock_transfer: {str(e)}")
        flash('An error occurred while accessing the database', 'error')
        return redirect(url_for('index'))
    except Exception as e:
        logger.error(f"Unexpected error in stock_transfer: {str(e)}")
        flash('An unexpected error occurred', 'error')
        return redirect(url_for('index'))
    

@app.route('/stock_transfers_report')
@login_required
@requires_permission('stocks')
def stock_transfers_report():
    conn = connect_to_db()
    transfers = []
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            query = """
                SELECT st.transfer_id, p.name AS product_name, 
                       sw.warehouse_name AS source_warehouse, dw.warehouse_name AS destination_warehouse,
                       st.ctns, st.dzns, st.pcs, st.transfer_date
                FROM stock_transfers st
                JOIN products p ON st.product_id = p.product_id
                JOIN warehouses sw ON st.source_warehouse_id = sw.warehouse_id
                JOIN warehouses dw ON st.destination_warehouse_id = dw.warehouse_id
            """
            params = []
            if not current_user.has_permission('settings'):
                query += " WHERE st.source_warehouse_id = %s OR st.destination_warehouse_id = %s"
                params.extend([session.get('warehouse_id'), session.get('warehouse_id')])

            query += " ORDER BY st.transfer_date DESC"
            cursor.execute(query, params)
            transfers = cursor.fetchall()
        except Exception as e:
            logger.error(f"Error fetching stock transfers: {str(e)}")
            flash(f"Error fetching stock transfers: {str(e)}", "error")
        finally:
            cursor.close()
            conn.close()
    return render_template('stock_transfers_report.html', transfers=transfers)



@app.route('/get_stock/<int:product_id>')
@login_required
@requires_permission('orders')
def get_stock(product_id):
    conn = None
    cursor = None
    try:
        conn = connect_to_db()
        if not conn:
            logger.error("Failed to connect to database in get_stock")
            return jsonify({'ctns': 0, 'dzns': 0, 'pcs': 0, 'pieces_per_case': 0}), 500
        cursor = conn.cursor(dictionary=True)
        cursor.execute("""
            SELECT i.ctns, i.dzns, i.pcs, p.pieces_per_case
            FROM inventory i
            JOIN products p ON i.product_id = p.product_id
            WHERE i.product_id = %s AND i.warehouse_id = %s
        """, (product_id, session.get('warehouse_id')))
        stock = cursor.fetchone()
        if not stock:
            return jsonify({'ctns': 0, 'dzns': 0, 'pcs': 0, 'pieces_per_case': 0})
        return jsonify({
            'ctns': stock['ctns'],
            'dzns': stock['dzns'],
            'pcs': stock['pcs'],
            'pieces_per_case': stock['pieces_per_case']
        })
    except Error as e:
        logger.error(f"Error fetching stock: {str(e)}")
        return jsonify({'ctns': 0, 'dzns': 0, 'pcs': 0, 'pieces_per_case': 0}), 500
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()


@stock_bp.route('/low_stock')
@login_required
def low_stock():
    if not current_user.has_permission('stocks'):
        flash('You do not have permission to access this page.', 'error')
        return redirect(url_for('index'))
    
    try:
        connection = connect_to_db()
        cursor = connection.cursor(dictionary=True)
        
        query = """
            SELECT p.brand, p.name, p.pieces_per_case, i.cases AS ctns, i.dozen AS dzns, i.pieces AS pcs,
                   i.value AS stock_value, i.volume_ton, i.total_pieces
            FROM inventory i
            JOIN products p ON i.product_id = p.product_id
            WHERE i.warehouse_id = %s AND i.total_pieces < 120
        """
        cursor.execute(query, (current_user.warehouse_id,))
        results = cursor.fetchall()
        
        cursor.execute("SELECT warehouse_name FROM warehouses WHERE warehouse_id = %s", (current_user.warehouse_id,))
        warehouse = cursor.fetchone()
        cursor.close()
        return render_template('low_stock.html', results=results, warehouse=warehouse)
    except Error as e:
        flash(f'Error fetching inventory: {e}', 'error')
        return redirect(url_for('index'))



from decimal import Decimal, InvalidOperation
from datetime import datetime, date

@stock_bp.route('/receive_stock', methods=['GET', 'POST'])
@login_required
@requires_permission('stocks')
def receive_stock():
    """Handle stock receiving with proper decimal validation and inventory sync"""
    def safe_decimal(value, default=0):
        """Safely convert any value to Decimal"""
        try:
            if value is None:
                return Decimal(default)
            if isinstance(value, Decimal):
                return value
            return Decimal(str(value).strip())
        except (InvalidOperation, TypeError, ValueError):
            return Decimal(default)

    with connect_to_db() as conn:
        cursor = conn.cursor(dictionary=True)
        
        try:
            # Get products with current inventory (calculated from total_pieces)
            cursor.execute("""
                SELECT 
                    p.product_id, p.name, p.sku_code, p.pieces_per_case,
                    p.price_no_tax, p.weight_per_piece,
                    COALESCE(i.total_pieces, 0) AS current_total,
                    FLOOR(COALESCE(i.total_pieces, 0)/p.pieces_per_case) AS current_ctns,
                    FLOOR((COALESCE(i.total_pieces, 0)%p.pieces_per_case)/12) AS current_dzns,
                    (COALESCE(i.total_pieces, 0)%p.pieces_per_case)%12 AS current_pcs
                FROM products p
                LEFT JOIN inventory i ON p.product_id = i.product_id AND i.warehouse_id = %s
                ORDER BY p.name
            """, (current_user.warehouse_id,))
            products = cursor.fetchall()
            
            # Get warehouses (for admins)
            cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses")
            warehouses = cursor.fetchall()
            
            if request.method == 'POST':
                warehouse_id = request.form.get('warehouse_id', type=int)
                batch_number = request.form.get('batch_number', '').strip()
                expiry_date = request.form.get('expiry_date') or None
                supplier = request.form.get('supplier', '').strip()
                
                # Validate warehouse
                if not warehouse_id:
                    flash('Please select a warehouse.', 'error')
                    return redirect(url_for('stock.receive_stock'))
                
                # Validate expiry date
                if expiry_date:
                    try:
                        expiry_date = datetime.strptime(expiry_date, '%Y-%m-%d').date()
                        if expiry_date < date.today():
                            flash('Expiry date cannot be in the past', 'error')
                            return redirect(url_for('stock.receive_stock'))
                    except ValueError:
                        flash('Invalid expiry date format (use YYYY-MM-DD)', 'error')
                        return redirect(url_for('stock.receive_stock'))
                
                updates = []
                receipts = []
                
                for product in products:
                    product_id = product['product_id']
                    pieces_per_case = product['pieces_per_case']
                    
                    # Safely get quantities
                    try:
                        cases = max(0, int(request.form.get(f'ctns_{product_id}', 0)))
                        dozen = max(0, int(request.form.get(f'dzns_{product_id}', 0)))
                        pieces = max(0, int(request.form.get(f'pcs_{product_id}', 0)))
                    except ValueError:
                        flash(f'Invalid quantity for {product["name"]}', 'error')
                        continue
                    
                    # Calculate total pieces being added
                    added_pieces = (cases * pieces_per_case) + (dozen * 12) + pieces
                    if added_pieces <= 0:
                        continue
                    
                    # Safely convert decimals
                    price = safe_decimal(product['price_no_tax'])
                    weight = safe_decimal(product.get('weight_per_piece'))
                    
                    # Calculate financials
                    value = added_pieces * price
                    volume_ton = added_pieces * weight
                    
                    # Prepare inventory update
                    updates.append((
                        product_id,
                        warehouse_id,
                        added_pieces,
                        float(value),
                        float(volume_ton)
                    ))
                    
                    # Prepare receipt record
                    receipts.append((
                        product_id,
                        warehouse_id,
                        cases,
                        dozen,
                        pieces,
                        added_pieces,
                        batch_number[:50] if batch_number else None,
                        expiry_date,
                        supplier[:100] if supplier else None,
                        current_user.id
                    ))
                
                if updates:
                    # Update inventory (atomic operation)
                    cursor.executemany("""
                        INSERT INTO inventory 
                        (product_id, warehouse_id, total_pieces, value, volume_ton)
                        VALUES (%s, %s, %s, %s, %s)
                        ON DUPLICATE KEY UPDATE
                            total_pieces = total_pieces + VALUES(total_pieces),
                            value = value + VALUES(value),
                            volume_ton = volume_ton + VALUES(volume_ton),
                            last_updated = CURRENT_TIMESTAMP
                    """, updates)
                    
                    # Sync unit columns
                    cursor.executemany("""
                        UPDATE inventory i
                        JOIN products p ON i.product_id = p.product_id
                        SET 
                            cases = FLOOR(i.total_pieces / p.pieces_per_case),
                            dozen = FLOOR((i.total_pieces % p.pieces_per_case) / 12),
                            pieces = (i.total_pieces % p.pieces_per_case) % 12
                        WHERE i.product_id = %s AND i.warehouse_id = %s
                    """, [(u[0], u[1]) for u in updates])
                    
                    # Insert receipt records
                    cursor.executemany("""
                        INSERT INTO stock_receipts (
                            product_id, warehouse_id, ctns, dzns, pcs, total_pieces,
                            batch_number, expiry_date, supplier, received_by, receipt_date
                        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, NOW())
                    """, receipts)
                    
                                        
                    conn.commit()
                    flash(f'Successfully received {len(receipts)} product(s)', 'success')
                else:
                    flash('No valid stock quantities provided', 'warning')
                
                return redirect(url_for('stock.receive_stock'))
            
            return render_template('receive_stock.html', 
                               products=products,
                               warehouses=warehouses,
                               current_warehouse=current_user.warehouse_id)
        
        except Exception as e:
            conn.rollback()
            logger.error(f"Error receiving stock: {str(e)}", exc_info=True)
            flash(f"Error: {str(e)}", "error")
            return redirect(url_for('stock.receive_stock'))
        
        finally:
            cursor.close()


@app.route('/stock_receipts')
@login_required
@requires_permission('stocks')
def stock_receipts():
    with connect_to_db() as conn:
        receipts = []
        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("""
                SELECT sr.receipt_id, p.name, w.warehouse_name, 
                       sr.ctns, sr.dzns, sr.pcs, sr.total_pieces,
                       sr.batch_number, sr.expiry_date, sr.supplier, 
                       u.username, sr.receipt_date
                FROM stock_receipts sr
                JOIN products p ON sr.product_id = p.product_id
                JOIN warehouses w ON sr.warehouse_id = w.warehouse_id
                JOIN users u ON sr.received_by = u.user_id
                ORDER BY sr.receipt_date DESC
            """)
            receipts = cursor.fetchall()
            logger.debug(f"Stock receipts fetched: {len(receipts)} records")
            for receipt in receipts:
                logger.debug(f"Receipt data: {receipt}")
        except Exception as e:
            logger.error(f"Error fetching stock receipts: {str(e)}")
            flash(f"Error fetching stock receipts: {str(e)}", "error")
        finally:
            cursor.close()
        return render_template('stock_receipts.html', receipts=receipts)

@stock_bp.route('/inventory_levels', methods=['GET'])
@login_required
def inventory_levels():
    try:
        warehouse_id = current_user.warehouse_id if not current_user.has_permission('settings') else None
        snapshot_datetime = request.args.get('snapshot_datetime')  # e.g., '2025-07-14T13:35'
        
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Base query for current inventory
                if not snapshot_datetime:
                    query = """
                        SELECT 
                            p.product_id,
                            p.brand, 
                            p.name AS product_name, 
                            p.sku_code,
                            p.pieces_per_case, 
                            i.cases AS ctns, 
                            i.dozen AS dzns, 
                            i.pieces AS pcs,
                            (i.cases * p.pieces_per_case + i.dozen * 12 + i.pieces) AS calculated_total,
                            i.value AS stock_value, 
                            COALESCE(i.volume_ton, 0) AS volume_ton,
                            w.warehouse_name
                        FROM products p
                        JOIN inventory i ON p.product_id = i.product_id
                        JOIN warehouses w ON i.warehouse_id = w.warehouse_id
                    """
                    params = []
                else:
                    # Query for historical inventory at or before snapshot_datetime
                    query = """
                        SELECT 
                            p.product_id,
                            p.brand, 
                            p.name AS product_name, 
                            p.sku_code,
                            p.pieces_per_case, 
                            h.cases AS ctns, 
                            h.dozen AS dzns, 
                            h.pieces AS pcs,
                            (h.cases * p.pieces_per_case + h.dozen * 12 + h.pieces) AS calculated_total,
                            h.value AS stock_value, 
                            COALESCE(h.volume_ton, 0) AS volume_ton,
                            w.warehouse_name,
                            h.snapshot_date
                        FROM products p
                        JOIN inventory_history h ON p.product_id = h.product_id
                        JOIN warehouses w ON h.warehouse_id = w.warehouse_id
                        WHERE h.snapshot_date <= %s
                        AND (h.product_id, h.warehouse_id, h.snapshot_date) IN (
                            SELECT product_id, warehouse_id, MAX(snapshot_date)
                            FROM inventory_history
                            WHERE snapshot_date <= %s
                            GROUP BY product_id, warehouse_id
                        )
                    """
                    params = [snapshot_datetime, snapshot_datetime]
                
                if warehouse_id:
                    query += " WHERE i.warehouse_id = %s" if not snapshot_datetime else " AND h.warehouse_id = %s"
                    params.append(warehouse_id)
                
                query += " ORDER BY p.brand, p.name"
                
                cursor.execute(query, params)
                inventory_data = cursor.fetchall()
                
                # Get available snapshot timestamps for dropdown
                cursor.execute("""
                    SELECT DISTINCT snapshot_date
                    FROM inventory_history 
                    ORDER BY snapshot_date DESC
                """)
                available_datetimes = [row['snapshot_date'].strftime('%Y-%m-%dT%H:%M') for row in cursor.fetchall()]
                
                warehouse_name = None
                if warehouse_id:
                    cursor.execute("SELECT warehouse_name FROM warehouses WHERE warehouse_id = %s", (warehouse_id,))
                    warehouse = cursor.fetchone()
                    warehouse_name = warehouse['warehouse_name'] if warehouse else None
                
                return render_template('inventory_levels.html', 
                                    inventory_data=inventory_data,
                                    is_admin=current_user.has_permission('settings'),
                                    warehouse_name=warehouse_name,
                                    available_datetimes=available_datetimes,
                                    selected_datetime=snapshot_datetime)

    except Error as e:
        logger.error(f"Error fetching inventory levels: {str(e)}")
        flash(f"Error fetching inventory: {str(e)}", "error")
        return redirect(url_for('index'))

@stock_bp.route('/sync_inventory_totals', methods=['POST'])
@login_required
@requires_permission('stocks')
def sync_inventory_totals():
    try:
        with connect_to_db() as conn:
            with conn.cursor() as cursor:
                # Update all inventory records to match calculated totals
                cursor.execute("""
                    UPDATE inventory i
                    JOIN products p ON i.product_id = p.product_id
                    SET i.total_pieces = (i.cases * p.pieces_per_case) + (i.dozen * 12) + i.pieces
                """)
                conn.commit()
                flash("Inventory totals synchronized successfully", "success")
    except Error as e:
        conn.rollback()
        logger.error(f"Error syncing inventory totals: {str(e)}")
        flash(f"Error syncing inventory: {str(e)}", "error")
    return redirect(url_for('stock.inventory_levels'))

@stock_bp.route('/export_inventory')
@login_required
def export_inventory():
    try:
        warehouse_id = current_user.warehouse_id if not current_user.has_permission('settings') else None
        
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                query = """
                    SELECT 
                        p.brand, p.name AS product_name, p.sku_code,
                        p.pieces_per_case, i.cases, i.dozen, i.pieces, 
                        i.total_pieces, i.value, i.volume_ton
                    FROM products p
                    JOIN inventory i ON p.product_id = i.product_id
                """
                params = []
                if warehouse_id:
                    query += " WHERE i.warehouse_id = %s"
                    params.append(warehouse_id)
                
                cursor.execute(query, params)
                data = cursor.fetchall()
                
                output = io.StringIO()
                writer = csv.DictWriter(output, fieldnames=data[0].keys() if data else [])
                writer.writeheader()
                writer.writerows(data)
                
                return Response(
                    output.getvalue(),
                    mimetype="text/csv",
                    headers={"Content-disposition": "attachment; filename=inventory_report.csv"}
                )
    except Error as e:
        logger.error(f"Error exporting inventory: {str(e)}")
        flash(f"Error exporting inventory: {str(e)}", "error")
        return redirect(url_for('stock.inventory_levels'))

@app.route('/manage_outlets', methods=['GET', 'POST'])
@login_required
@requires_permission('outlets')
def manage_outlets():
    form = OutletForm()
    conn = connect_to_db()
    outlets = []
    selected_outlet = None

    # Populate form choices
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT outlet_type_id, outlet_type_name FROM outlet_types")
            form.outlet_type.choices = [(row['outlet_type_name'], row['outlet_type_name']) for row in cursor.fetchall()]
            cursor.execute("SELECT user_id, username FROM users WHERE role_id = (SELECT role_id FROM roles WHERE role_name = 'sales_rep')")
            form.rep_id.choices = [(0, 'None')] + [(row['user_id'], row['username']) for row in cursor.fetchall()]
        except Exception as e:
            logger.error(f"Error fetching form choices: {str(e)}")
            flash(f"Error fetching form choices: {str(e)}", "error")
        finally:
            cursor.close()

    # Handle form submission for editing
    if form.validate_on_submit():
        outlet_id = request.form.get('outlet_id')
        if not outlet_id:
            flash("No outlet selected for editing", "error")
            return redirect(url_for('manage_outlets'))
        
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT outlet_type_id FROM outlet_types WHERE outlet_type_name = %s", (form.outlet_type.data,))
            outlet_type_id = cursor.fetchone()
            if not outlet_type_id:
                flash("Invalid outlet type", "error")
                return redirect(url_for('manage_outlets'))
            outlet_type_id = outlet_type_id[0]
            
            rep_id = form.rep_id.data if form.rep_id.data != 0 else None
            cursor.execute("""
                UPDATE outlets
                SET name = %s, outlet_type_id = %s, phone = %s, email = %s, latitude = %s, longitude = %s,
                    area = %s, territory = %s, building_description = %s, kra_pin = %s, rep_id = %s, status = %s
                WHERE outlet_id = %s
            """, (form.name.data, outlet_type_id, form.phone.data, form.email.data, form.latitude.data, form.longitude.data,
                  form.area.data, form.territory.data, form.building_description.data, form.kra_pin.data, rep_id,
                  form.status.data, outlet_id))
            conn.commit()
            flash(f"Outlet {form.name.data} updated successfully", "success")
        except Exception as e:
            logger.error(f"Error updating outlet: {str(e)}")
            flash(f"Error updating outlet: {str(e)}", "error")
        finally:
            cursor.close()
        return redirect(url_for('manage_outlets'))

    # Fetch outlets for display
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("""
                SELECT 
                    o.outlet_id,
                    o.name AS outlet_name,
                    ot.outlet_type_name,
                    o.phone,
                    o.email,
                    o.latitude,
                    o.longitude,
                    o.area,
                    o.territory,
                    o.building_description,
                    o.kra_pin,
                    u.username AS sales_rep,
                    o.status
                FROM outlets o
                JOIN outlet_types ot ON o.outlet_type_id = ot.outlet_type_id
                LEFT JOIN users u ON o.rep_id = u.user_id
                ORDER BY o.name
            """)
            outlets = cursor.fetchall()
            
            # Fetch selected outlet for editing
            outlet_id = request.args.get('outlet_id')
            if outlet_id:
                cursor.execute("""
                    SELECT 
                        o.outlet_id,
                        o.name AS outlet_name,
                        ot.outlet_type_name,
                        o.phone,
                        o.email,
                        o.latitude,
                        o.longitude,
                        o.area,
                        o.territory,
                        o.building_description,
                        o.kra_pin,
                        o.rep_id,
                        o.status
                    FROM outlets o
                    JOIN outlet_types ot ON o.outlet_type_id = ot.outlet_type_id
                    WHERE o.outlet_id = %s
                """, (outlet_id,))
                selected_outlet = cursor.fetchone()
                if selected_outlet:
                    form.name.data = selected_outlet['outlet_name']
                    form.outlet_type.data = selected_outlet['outlet_type_name']
                    form.phone.data = selected_outlet['phone']
                    form.email.data = selected_outlet['email']
                    form.latitude.data = str(selected_outlet['latitude'])
                    form.longitude.data = str(selected_outlet['longitude'])
                    form.area.data = selected_outlet['area']
                    form.territory.data = selected_outlet['territory']
                    form.building_description.data = selected_outlet['building_description']
                    form.kra_pin.data = selected_outlet['kra_pin']
                    form.rep_id.data = selected_outlet['rep_id'] or 0
                    form.status.data = selected_outlet['status']
        except Exception as e:
            logger.error(f"Error fetching outlets: {str(e)}")
            flash(f"Error fetching outlets: {str(e)}", "error")
        finally:
            cursor.close()
            conn.close()

    return render_template('admin_outlets.html', outlets=outlets, form=form, selected_outlet=selected_outlet)



@app.route('/upload_price_list', methods=['GET', 'POST'])
@login_required
@requires_permission('products')
def upload_price_list():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('No file part in the request', 'error')
            return redirect(request.url)
        file = request.files['file']
        if file.filename == '':
            flash('No file selected', 'error')
            return redirect(request.url)
        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            try:
                file.save(filepath)
                df = pd.read_excel(filepath)
                required_columns = ['product_id', 'unit_price', 'effective_date', 'warehouse_id']
                if not all(col in df.columns for col in required_columns):
                    flash(f'Excel file missing required columns: {", ".join(required_columns)}', 'error')
                    return redirect(request.url)

                conn = connect_to_db()
                if not conn:
                    flash('Database connection failed', 'error')
                    return redirect(request.url)

                cursor = conn.cursor(dictionary=True)
                cursor.execute("SELECT product_id FROM products")
                valid_product_ids = {row['product_id'] for row in cursor.fetchall()}
                cursor.execute("SELECT warehouse_id FROM warehouses")
                valid_warehouse_ids = {row['warehouse_id'] for row in cursor.fetchall()} | {None}

                errors = []
                success_count = 0
                for index, row in df.iterrows():
                    try:
                        product_id = int(row['product_id'])
                        unit_price = float(row['unit_price'])
                        effective_date = pd.to_datetime(row['effective_date']).date()
                        expiry_date = pd.to_datetime(row['expiry_date']).date() if pd.notna(row['expiry_date']) else None
                        warehouse_id = int(row['warehouse_id']) if pd.notna(row['warehouse_id']) else None

                        if product_id not in valid_product_ids:
                            errors.append(f"Row {index + 2}: Invalid product_id '{product_id}'")
                            continue
                        if warehouse_id not in valid_warehouse_ids:
                            errors.append(f"Row {index + 2}: Invalid warehouse_id '{warehouse_id}'")
                            continue
                        if unit_price <= 0:
                            errors.append(f"Row {index + 2}: Unit price must be positive")
                            continue

                        cursor.execute("""
                            INSERT INTO price_lists (product_id, unit_price, effective_date, expiry_date, warehouse_id)
                            VALUES (%s, %s, %s, %s, %s)
                        """, (product_id, unit_price, effective_date, expiry_date, warehouse_id))
                        success_count += 1
                    except ValueError as e:
                        errors.append(f"Row {index + 2}: Invalid data - {str(e)}")
                    except Exception as e:
                        errors.append(f"Row {index + 2}: Error - {str(e)}")

                conn.commit()
                cursor.close()
                conn.close()

                if success_count > 0:
                    flash(f"Successfully imported {success_count} prices", "success")
                if errors:
                    flash("Some rows failed to import: " + "; ".join(errors), "error")
            except Exception as e:
                logger.error(f"Error processing price list: {str(e)}")
                flash(f"Error processing file: {str(e)}", "error")
            finally:
                if os.path.exists(filepath):
                    os.remove(filepath)
            return redirect(url_for('index'))
        else:
            flash('Invalid file type. Only .xlsx and .xls files are allowed', 'error')
            return redirect(request.url)

    return render_template('upload_price_list.html')

@app.route('/download_price_list_template')
@login_required
@requires_permission('products')
def download_price_list_template():
    try:
        df = pd.DataFrame(columns=['product_id', 'unit_price', 'effective_date', 'expiry_date', 'warehouse_id'])
        comments = {
            'product_id': 'Required: Product ID from products table',
            'unit_price': 'Required: Price per unit (e.g., 10.50)',
            'effective_date': 'Required: Effective date (YYYY-MM-DD)',
            'expiry_date': 'Optional: Expiry date (YYYY-MM-DD)',
            'warehouse_id': 'Optional: Warehouse ID (leave blank for no warehouse)'
        }
        with pd.ExcelWriter('price_list_template.xlsx', engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name='PriceList', index=False)
            worksheet = writer.sheets['PriceList']
            for col, comment in comments.items():
                col_idx = df.columns.get_loc(col)
                worksheet.write_comment(0, col_idx, comment)
        return send_file('price_list_template.xlsx', as_attachment=True, download_name='price_list_template.xlsx')
    except Exception as e:
        logger.error(f"Error generating price list template: {str(e)}")
        flash(f"Error generating template: {str(e)}", "error")
        return redirect(url_for('index'))


@app.route('/active_users')
@login_required
@requires_permission('settings')
def active_users():
    return render_template('active_users.html')

@app.route('/sales_report')
@login_required
@requires_permission('reports')
def sales_report():
    conn = connect_to_db()
    results = []
    if conn:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT p.name, SUM(oi.quantity) as total_sold, SUM(oi.unit_price_incl_tax * oi.quantity) as revenue
            FROM order_items oi
            JOIN products p ON oi.product_id = p.product_id
            GROUP BY p.product_id
        """)
        results = cursor.fetchall()
        cursor.close()
        conn.close()
    return render_template('sales_report.html', results=results)

@app.route('/assign_warehouse', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def assign_warehouse():
    conn = connect_to_db()
    if not conn:
        flash("Database connection failed", "error")
        return redirect(url_for('index'))
    
    try:
        cursor = conn.cursor(dictionary=True)
        
        if request.method == 'POST':
            user_id = request.form.get('user_id')
            warehouse_id = request.form.get('warehouse_id')
            
            if not user_id or not warehouse_id:
                flash("Please select both user and warehouse", "error")
            else:
                cursor.execute("""
                    SELECT assignment_id FROM user_warehouses 
                    WHERE user_id = %s AND warehouse_id = %s
                """, (user_id, warehouse_id))
                existing = cursor.fetchone()
                
                if existing:
                    flash("This warehouse is already assigned to the selected user", "warning")
                else:
                    cursor.execute("""
                        INSERT INTO user_warehouses (user_id, warehouse_id, assigned_by)
                        VALUES (%s, %s, %s)
                    """, (user_id, warehouse_id, current_user.id))
                    conn.commit()
                    flash("Warehouse assigned successfully", "success")
        
        cursor.execute("""
            SELECT user_id, username FROM users 
            WHERE user_id != %s ORDER BY username
        """, (current_user.id,))
        users = cursor.fetchall()
        
        cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses ORDER BY warehouse_name")
        warehouses = cursor.fetchall()
        
        cursor.execute("""
            SELECT uw.assignment_id, u.user_id, u.username, w.warehouse_id, w.warehouse_name
            FROM user_warehouses uw
            JOIN users u ON uw.user_id = u.user_id
            JOIN warehouses w ON uw.warehouse_id = w.warehouse_id
            ORDER BY u.username, w.warehouse_name
        """)
        assignments = cursor.fetchall()
        
    except Exception as e:
        logger.error(f"Error assigning warehouse: {str(e)}")
        flash(f"Error: {str(e)}", "error")
        conn.rollback()
    finally:
        cursor.close()
        conn.close()
    
    return render_template('assign_warehouse.html', 
                         users=users, 
                         warehouses=warehouses,
                         assignments=assignments)

@app.route('/unassign_warehouse/<int:assignment_id>', methods=['POST'])
@login_required
@requires_permission('settings')
def unassign_warehouse(assignment_id):
    conn = connect_to_db()
    if not conn:
        flash("Database connection failed", "error")
        return redirect(url_for('assign_warehouse'))
    
    try:
        cursor = conn.cursor()
        cursor.execute("DELETE FROM user_warehouses WHERE assignment_id = %s", (assignment_id,))
        conn.commit()
        flash("Warehouse unassigned successfully", "success")
    except Exception as e:
        logger.error(f"Error unassigning warehouse: {str(e)}")
        flash(f"Error: {str(e)}", "error")
        conn.rollback()
    finally:
        cursor.close()
        conn.close()
    
    return redirect(url_for('assign_warehouse'))

@app.route('/debug_session')
@login_required
def debug_session():
    return jsonify({
        'user_id': current_user.id,
        'warehouse_id': session.get('warehouse_id'),
        'warehouse_name': session.get('warehouse_name')
    })
@app.route('/debug_request', methods=['GET', 'POST'])
@login_required
def debug_request():
    return jsonify({
        'method': request.method,
        'form': request.form.to_dict(),
        'args': request.args.to_dict(),
        'url': request.url,
        'headers': dict(request.headers)
    })
@app.route('/register', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def register():
    form = RegistrationForm()
    conn = None
    cursor = None
    
    try:
        conn = connect_to_db()
        if not conn:
            flash("Database connection failed", "error")
            return redirect(url_for('index'))
            
        cursor = conn.cursor(dictionary=True)
        
        # Get warehouses and roles for dropdowns
        cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses ORDER BY warehouse_name")
        warehouses = cursor.fetchall()
        
        cursor.execute("SELECT role_id, role_name FROM roles ORDER BY role_name")
        roles = cursor.fetchall()
        
        # Populate form choices
        form.role_id.choices = [(role['role_id'], role['role_name']) for role in roles]
        form.warehouse_id.choices = [(wh['warehouse_id'], wh['warehouse_name']) for wh in warehouses]
        form.warehouse_id.choices.insert(0, ('', 'No warehouse assigned'))
        
        if request.method == 'POST' and form.validate_on_submit():
            username = form.username.data
            email = form.email.data
            
            # Check for existing user
            cursor.execute("""
                SELECT user_id FROM users 
                WHERE username = %s OR email = %s
            """, (username, email if email else None))
            
            if cursor.fetchone():
                flash("Username or email already exists", "error")
            else:
                hashed_password = generate_password_hash(form.password.data)
                
                cursor.execute("""
                    INSERT INTO users 
                    (first_name, last_name, phone, email, username, password, role_id, warehouse_id)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """, (
                    form.first_name.data,
                    form.last_name.data,
                    form.phone.data,
                    form.email.data,
                    form.username.data,
                    hashed_password,
                    form.role_id.data,
                    form.warehouse_id.data if form.warehouse_id.data else None
                ))
                conn.commit()
                flash("User registered successfully", "success")
                return redirect(url_for('manage_users'))
        
    except Exception as e:
        logger.error(f"Error registering user: {str(e)}", exc_info=True)
        flash(f"An error occurred: {str(e)}", "error")
        if conn:
            conn.rollback()
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()
    
    return render_template('register.html', 
                         form=form,
                         warehouses=warehouses,
                         roles=roles)

@app.route('/manage_users')
@login_required
@requires_permission('settings')
def manage_users():
    conn = connect_to_db()
    users = []
    roles = []
    
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("""
                SELECT u.*, r.role_name, w.warehouse_name 
                FROM users u
                LEFT JOIN roles r ON u.role_id = r.role_id
                LEFT JOIN warehouses w ON u.warehouse_id = w.warehouse_id
                ORDER BY u.last_name, u.first_name
            """)
            users = cursor.fetchall()
            
            cursor.execute("SELECT role_id, role_name FROM roles ORDER BY role_name")
            roles = cursor.fetchall()
            
        except Exception as e:
            logger.error(f"Error fetching users: {str(e)}")
            flash(f"Error fetching users: {str(e)}", "error")
        finally:
            cursor.close()
            conn.close()
    
    return render_template('manage_users.html', users=users, roles=roles)

@app.route('/add_user', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def add_user():
    form = RegistrationForm()
    conn = connect_to_db()
    if conn:
        cursor = conn.cursor()
        cursor.execute("SELECT role_id, role_name FROM roles ORDER BY role_name")
        form.role_id.choices = [(r[0], r[1]) for r in cursor.fetchall()]
        cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses ORDER BY warehouse_name")
        form.warehouse_id.choices = [(0, 'None')] + [(w[0], w[1]) for w in cursor.fetchall()]
        cursor.close()
        conn.close()

    if request.method == 'POST' and form.validate_on_submit():
        first_name = form.first_name.data
        last_name = form.last_name.data
        phone = form.phone.data
        email = form.email.data
        username = form.username.data
        password = generate_password_hash(form.password.data)
        role_id = form.role_id.data
        warehouse_id = form.warehouse_id.data if form.warehouse_id.data != 0 else None

        try:
            conn = connect_to_db()
            if conn:
                cursor = conn.cursor()
                cursor.execute("SELECT username FROM users WHERE username = %s", (username,))
                if cursor.fetchone():
                    flash(f"Username '{username}' already exists", "error")
                    return render_template('add_user.html', form=form)

                cursor.execute("SELECT email FROM users WHERE email = %s", (email,))
                if cursor.fetchone():
                    flash(f"Email '{email}' already exists", "error")
                    return render_template('add_user.html', form=form)

                cursor.execute("""
                    INSERT INTO users (first_name, last_name, phone, email, username, password, role_id, warehouse_id)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """, (first_name, last_name, phone, email, username, password, role_id, warehouse_id))
                conn.commit()
                cursor.close()
                conn.close()
                flash(f"User '{username}' added successfully", "success")
                return redirect(url_for('index'))
            else:
                flash("Database connection failed", "error")
        except Exception as e:
            logger.error(f"Error adding user: {str(e)}")
            flash(f"Error: {e}", "error")
        finally:
            if conn:
                conn.close()
    return render_template('add_user.html', form=form)

@app.route('/edit_user/<int:user_id>', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def edit_user(user_id):
    conn = connect_to_db()
    warehouses = []
    roles = []
    user = None
    
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            
            cursor.execute("SELECT warehouse_id, warehouse_name FROM warehouses ORDER BY warehouse_name")
            warehouses = cursor.fetchall()
            
            cursor.execute("SELECT role_id, role_name FROM roles ORDER BY role_name")
            roles = cursor.fetchall()
            
            if request.method == 'POST':
                first_name = request.form['first_name']
                last_name = request.form['last_name']
                phone = request.form['phone']
                email = request.form['email']
                username = request.form['username']
                password = request.form.get('password')
                warehouse_id = request.form.get('warehouse_id') or None
                role_id = request.form['role_id']
                
                cursor.execute("""
                    SELECT user_id FROM users 
                    WHERE (username = %s OR email = %s) AND user_id != %s
                """, (username, email, user_id))
                
                if cursor.fetchone():
                    flash("Username or email already exists", "error")
                else:
                    update_fields = {
                        'first_name': first_name,
                        'last_name': last_name,
                        'phone': phone,
                        'email': email,
                        'username': username,
                        'warehouse_id': warehouse_id,
                        'role_id': role_id
                    }
                    
                    if password:
                        hashed_password = generate_password_hash(password)
                        update_fields['password'] = hashed_password
                    
                    set_clause = ', '.join([f"{field} = %s" for field in update_fields.keys()])
                    values = list(update_fields.values())
                    values.append(user_id)
                    
                    cursor.execute(f"""
                        UPDATE users SET
                            {set_clause}
                        WHERE user_id = %s
                    """, values)
                    
                    conn.commit()
                    flash("User updated successfully", "success")
                    return redirect(url_for('manage_users'))
            
            cursor.execute("""
                SELECT u.*, r.role_name 
                FROM users u
                LEFT JOIN roles r ON u.role_id = r.role_id
                WHERE u.user_id = %s
            """, (user_id,))
            user = cursor.fetchone()
            
        except Exception as e:
            logger.error(f"Error editing user: {str(e)}")
            flash(f"Error: {str(e)}", "error")
            conn.rollback()
        finally:
            cursor.close()
            conn.close()
    
    if not user:
        flash("User not found", "error")
        return redirect(url_for('manage_users'))
    
    return render_template('edit_user.html', 
                         user=user, 
                         warehouses=warehouses,
                         roles=roles)

@app.route('/delete_user/<int:user_id>', methods=['POST'])
@login_required
@requires_permission('settings')
def delete_user(user_id):
    conn = connect_to_db()
    if not conn:
        flash("Database connection failed", "error")
        return redirect(url_for('manage_users'))
    
    try:
        cursor = conn.cursor()
        if user_id == current_user.id:
            flash("You cannot delete your own account", "error")
        else:
            cursor.execute("DELETE FROM users WHERE user_id = %s", (user_id,))
            conn.commit()
            flash("User deleted successfully", "success")
    except Exception as e:
        logger.error(f"Error deleting user: {str(e)}")
        flash(f"Error: {str(e)}", "error")
        conn.rollback()
    finally:
        cursor.close()
        conn.close()
    
    return redirect(url_for('manage_users'))

@app.route('/rep_kpi')
@login_required
@requires_permission('reports')
def rep_kpi():
    conn = connect_to_db()
    results = []
    if conn:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT r.rep_id, r.rep_name, r.target_sales, COALESCE(SUM(o.total_amount_incl_tax), 0) as actual_sales
            FROM sales_reps r
            LEFT JOIN orders o ON r.rep_id = o.sales_rep_id
            GROUP BY r.rep_id
        """)
        results = cursor.fetchall()
        cursor.close()
        conn.close()
    return render_template('rep_kpi.html', results=results)

@app.route('/export_pjp_outlets')
@login_required
@requires_permission('settings')
def export_pjp_outlets():
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT u.first_name, u.last_name, o.name AS outlet_name, poa.day_of_week
                    FROM pjp_outlet_assignments poa
                    JOIN users u ON poa.rep_id = u.user_id
                    JOIN outlets o ON poa.outlet_id = o.outlet_id
                    ORDER BY u.first_name, u.last_name, poa.day_of_week, o.name
                """)
                assignments = cursor.fetchall()
                df = pd.DataFrame(assignments)
                csv_buffer = io.StringIO()
                df.to_csv(csv_buffer, index=False)
                return send_file(
                    io.BytesIO(csv_buffer.getvalue().encode('utf-8')),
                    mimetype='text/csv',
                    as_attachment=True,
                    download_name="pjp_outlet_assignments.csv"
                )
    except Error as e:
        logger.error(f"Error exporting PJP outlets: {str(e)}")
        flash(f"Database error: {str(e)}", "error")
        return redirect(url_for('manage_pjp_outlets'))

@app.route('/manage_pjp', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def manage_pjp():
    form = PJPForm()  # Initialize form for CSRF and submission
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Verify schema
                cursor.execute("SHOW TABLES LIKE 'roles'")
                if not cursor.fetchone():
                    flash("Error: 'roles' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW TABLES LIKE 'outlets'")
                if not cursor.fetchone():
                    flash("Error: 'outlets' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW TABLES LIKE 'pjp_schedules'")
                if not cursor.fetchone():
                    flash("Error: 'pjp_schedules' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW COLUMNS FROM outlets LIKE 'status'")
                if not cursor.fetchone():
                    flash("Error: 'status' column not found in outlets table", "error")
                    return redirect(url_for('index'))

                # Check for dealership_id instead of outlet_id in pjp_schedules
                cursor.execute("SHOW COLUMNS FROM pjp_schedules LIKE 'dealership_id'")
                if cursor.fetchone():
                    cursor.execute("SELECT COUNT(*) FROM pjp_schedules WHERE dealership_id IS NOT NULL")
                    non_null_count = cursor.fetchone()['COUNT(*)']
                    if non_null_count > 0:
                        logger.warning(f"Found {non_null_count} rows with non-NULL dealership_id in pjp_schedules")
                else:
                    cursor.execute("SELECT COUNT(*) FROM pjp_schedules WHERE outlet_id IS NOT NULL")
                    non_null_count = cursor.fetchone()['COUNT(*)']
                    if non_null_count > 0:
                        logger.warning(f"Found {non_null_count} rows with non-NULL outlet_id in pjp_schedules")

                # Get all sales reps with their outlet info
                cursor.execute("""
                    SELECT 
                        u.user_id, 
                        u.username, 
                        u.first_name, 
                        u.last_name,
                        u.email,
                        COUNT(o.outlet_id) as outlet_count,
                        GROUP_CONCAT(o.name SEPARATOR ', ') as outlet_names
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    LEFT JOIN outlets o ON u.user_id = o.rep_id AND o.status = 'Approved'
                    WHERE r.role_name = 'sales_rep'
                    GROUP BY u.user_id
                    ORDER BY u.first_name, u.last_name
                """)
                sales_reps = cursor.fetchall()

                # Get existing PJP day assignments
                cursor.execute("SELECT rep_id, day_of_week FROM pjp_schedules")
                existing_day_assignments = {}
                for row in cursor.fetchall():
                    if row['rep_id'] not in existing_day_assignments:
                        existing_day_assignments[row['rep_id']] = []
                    existing_day_assignments[row['rep_id']].append(row['day_of_week'])

                # Get existing outlet-day assignments for display
                cursor.execute("""
                    SELECT poa.assignment_id, poa.rep_id, poa.outlet_id, o.name AS outlet_name, poa.day_of_week
                    FROM pjp_outlet_assignments poa
                    JOIN outlets o ON poa.outlet_id = o.outlet_id
                """)
                outlet_assignments = {}
                for row in cursor.fetchall():
                    rep_id = row['rep_id']
                    if rep_id not in outlet_assignments:
                        outlet_assignments[rep_id] = {}
                    if row['day_of_week'] not in outlet_assignments[rep_id]:
                        outlet_assignments[rep_id][row['day_of_week']] = []
                    outlet_assignments[rep_id][row['day_of_week']].append({
                        'assignment_id': row['assignment_id'],
                        'outlet_id': row['outlet_id'],
                        'outlet_name': row['outlet_name']
                    })

                if request.method == 'POST' and form.validate_on_submit():
                    # Handle day assignments for FSR schedule visibility
                    cursor.execute("TRUNCATE TABLE pjp_schedules")
                    for rep in sales_reps:
                        for day in DAYS_OF_WEEK:
                            field_name = f"rep_{rep['user_id']}_{day.lower()}"
                            if field_name in request.form:
                                cursor.execute("""
                                    INSERT INTO pjp_schedules (rep_id, day_of_week, outlet_id)
                                    VALUES (%s, %s, NULL)
                                """, (rep['user_id'], day))
                    conn.commit()
                    flash("PJP day schedule updated successfully", "success")
                    logger.info(f"PJP day schedule updated by user {current_user.id}")
                    return redirect(url_for('manage_pjp'))

                # Prepare assignment data for template
                assignment_data = {}
                for rep in sales_reps:
                    rep_id = rep['user_id']
                    assignment_data[rep_id] = {
                        'rep': rep,
                        'days': {},
                        'outlets': outlet_assignments.get(rep_id, {})
                    }
                    for day in DAYS_OF_WEEK:
                        is_checked = rep_id in existing_day_assignments and day in existing_day_assignments[rep_id]
                        assignment_data[rep_id]['days'][day] = is_checked

    except Error as e:
        logger.error(f"Database error in manage_pjp: {str(e)}", exc_info=True)
        flash(f"Database error: {str(e)}", "error")
        return redirect(url_for('index'))
    except Exception as e:
        logger.error(f"Template or unexpected error in manage_pjp: {str(e)}", exc_info=True)
        flash(f"Error: {str(e)}", "error")
        return redirect(url_for('index'))

    return render_template('manage_pjp.html',
                         form=form,
                         sales_reps=sales_reps,
                         assignment_data=assignment_data,
                         days=DAYS_OF_WEEK,
                         current_user=current_user)

@app.route('/manage_pjp_outlets', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def manage_pjp_outlets():
    form = PJPOutletAssignmentForm()
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Verify schema
                cursor.execute("SHOW TABLES LIKE 'roles'")
                if not cursor.fetchone():
                    flash("Error: 'roles' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW TABLES LIKE 'outlets'")
                if not cursor.fetchone():
                    flash("Error: 'outlets' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW TABLES LIKE 'pjp_schedules'")
                if not cursor.fetchone():
                    flash("Error: 'pjp_schedules' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW TABLES LIKE 'pjp_outlet_assignments'")
                if not cursor.fetchone():
                    flash("Error: 'pjp_outlet_assignments' table not found in database", "error")
                    return redirect(url_for('index'))
                cursor.execute("SHOW COLUMNS FROM outlets LIKE 'status'")
                if not cursor.fetchone():
                    flash("Error: 'status' column not found in outlets table", "error")
                    return redirect(url_for('index'))

                # Check for non-NULL outlet_id in pjp_schedules
                cursor.execute("SELECT COUNT(*) FROM pjp_schedules WHERE outlet_id IS NOT NULL")
                non_null_count = cursor.fetchone()['COUNT(*)']
                if non_null_count > 0:
                    logger.warning(f"Found {non_null_count} rows with non-NULL outlet_id in pjp_schedules")

                # Get all sales reps with their outlet info
                cursor.execute("""
                    SELECT 
                        u.user_id, 
                        u.username, 
                        u.first_name, 
                        u.last_name,
                        u.email,
                        COUNT(o.outlet_id) as outlet_count,
                        GROUP_CONCAT(o.name SEPARATOR ', ') as outlet_names
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    LEFT JOIN outlets o ON u.user_id = o.rep_id AND o.status = 'Approved'
                    WHERE r.role_name = 'sales_rep'
                    GROUP BY u.user_id
                    ORDER BY u.first_name, u.last_name
                """)
                sales_reps = cursor.fetchall()

                # Get existing outlet-day assignments
                cursor.execute("""
                    SELECT poa.assignment_id, poa.rep_id, poa.outlet_id, o.name AS outlet_name, poa.day_of_week
                    FROM pjp_outlet_assignments poa
                    JOIN outlets o ON poa.outlet_id = o.outlet_id
                """)
                outlet_assignments = {}
                for row in cursor.fetchall():
                    rep_id = row['rep_id']
                    if rep_id not in outlet_assignments:
                        outlet_assignments[rep_id] = {}
                    if row['day_of_week'] not in outlet_assignments[rep_id]:
                        outlet_assignments[rep_id][row['day_of_week']] = []
                    outlet_assignments[rep_id][row['day_of_week']].append({
                        'assignment_id': row['assignment_id'],
                        'outlet_id': row['outlet_id'],
                        'outlet_name': row['outlet_name']
                    })

                if request.method == 'POST':
                    if 'action' in request.form and request.form['action'] == 'assign_outlet' and form.validate_on_submit():
                        # Handle outlet-day assignments (no pjp_schedules restriction)
                        rep_id = request.form.get('rep_id', type=int)
                        selected_outlets = request.form.getlist('outlet_ids')
                        day_of_week = form.day_of_week.data
                        
                        # Verify rep_id is a sales rep
                        cursor.execute("""
                            SELECT user_id 
                            FROM users u
                            JOIN roles r ON u.role_id = r.role_id
                            WHERE u.user_id = %s AND r.role_name = 'sales_rep'
                        """, (rep_id,))
                        if not cursor.fetchone():
                            flash("Invalid sales representative selected", "error")
                            logger.error(f"Invalid sales rep ID: {rep_id}")
                        else:
                            success_count = 0
                            for outlet_id in selected_outlets:
                                outlet_id = int(outlet_id)
                                # Check if outlet is assigned to the rep in outlets table
                                cursor.execute("""
                                    SELECT outlet_id 
                                    FROM outlets 
                                    WHERE outlet_id = %s AND rep_id = %s
                                """, (outlet_id, rep_id))
                                if not cursor.fetchone():
                                    flash(f"Outlet ID {outlet_id} is not assigned to this sales representative", "error")
                                    logger.warning(f"Outlet ID {outlet_id} not assigned to rep {rep_id}")
                                    continue
                                # Check one-rep-per-outlet rule in pjp_outlet_assignments
                                cursor.execute("""
                                    SELECT rep_id 
                                    FROM pjp_outlet_assignments 
                                    WHERE outlet_id = %s AND rep_id != %s
                                """, (outlet_id, rep_id))
                                conflicting_rep = cursor.fetchone()
                                if conflicting_rep:
                                    flash(f"Outlet ID {outlet_id} is already assigned to another sales representative", "error")
                                    logger.warning(f"Outlet ID {outlet_id} already assigned to rep {conflicting_rep['rep_id']}")
                                    continue
                                # Check for existing assignment
                                cursor.execute("""
                                    SELECT assignment_id 
                                    FROM pjp_outlet_assignments 
                                    WHERE rep_id = %s AND outlet_id = %s AND day_of_week = %s
                                """, (rep_id, outlet_id, day_of_week))
                                if cursor.fetchone():
                                    flash(f"Outlet ID {outlet_id} already assigned to {day_of_week}", "warning")
                                    logger.info(f"Duplicate assignment attempted for rep {rep_id}, outlet {outlet_id}, day {day_of_week}")
                                    continue
                                # Assign outlet
                                cursor.execute("""
                                    INSERT INTO pjp_outlet_assignments (rep_id, outlet_id, day_of_week)
                                    VALUES (%s, %s, %s)
                                """, (rep_id, outlet_id, day_of_week))
                                success_count += 1
                            conn.commit()
                            if success_count > 0:
                                flash(f"{success_count} outlet(s) assigned to {day_of_week} successfully", "success")
                                logger.info(f"Assigned {success_count} outlets to rep {rep_id} for {day_of_week}")
                            else:
                                flash("No outlets were assigned", "warning")

                    elif 'action' in request.form and request.form['action'] == 'remove_outlet':
                        assignment_id = request.form.get('assignment_id', type=int)
                        cursor.execute("DELETE FROM pjp_outlet_assignments WHERE assignment_id = %s", (assignment_id,))
                        conn.commit()
                        flash("Outlet assignment removed successfully", "success")
                        logger.info(f"Removed outlet assignment ID {assignment_id}")

                    return redirect(url_for('manage_pjp_outlets'))

                # Prepare assignment data for template
                assignment_data = {}
                for rep in sales_reps:
                    rep_id = rep['user_id']
                    assignment_data[rep_id] = {
                        'rep': rep,
                        'outlets': outlet_assignments.get(rep_id, {})
                    }

    except Error as e:
        logger.error(f"Database error in manage_pjp_outlets: {str(e)}", exc_info=True)
        flash(f"Database error: {str(e)}", "error")
        return redirect(url_for('index'))
    except Exception as e:
        logger.error(f"Unexpected error in manage_pjp_outlets: {str(e)}", exc_info=True)
        flash(f"Unexpected error: {str(e)}", "error")
        return redirect(url_for('index'))

    return render_template('manage_pjp_outlets.html',
                         form=form,
                         sales_reps=sales_reps,
                         assignment_data=assignment_data,
                         days=DAYS_OF_WEEK,
                         current_user=current_user)

@app.route('/view_pjp', methods=['GET', 'POST'])
@login_required
@requires_permission('orders')
def view_pjp():
    # Get filter values from form
    selected_rep_id = request.form.get('rep_id', type=int, default=current_user.id if not current_user.has_permission('settings') else None)
    selected_day = request.form.get('day', '')

    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Get all sales reps for filter dropdown (for admins)
                cursor.execute("""
                    SELECT user_id, first_name, last_name
                    FROM users u
                    JOIN roles r ON u.role_id = r.role_id
                    WHERE r.role_name = 'sales_rep'
                    ORDER BY first_name, last_name
                """)
                sales_reps = cursor.fetchall()

                # Get assigned days for the current user (or selected rep for admins)
                rep_id = selected_rep_id if selected_rep_id and current_user.has_permission('settings') else current_user.id
                cursor.execute("""
                    SELECT day_of_week 
                    FROM pjp_schedules 
                    WHERE rep_id = %s
                """, (rep_id,))
                assigned_days = [row['day_of_week'] for row in cursor.fetchall()]
                logger.info(f"FSR {rep_id} has {len(assigned_days)} assigned days: {assigned_days}")

                # Fetch assignments
                query = """
                    SELECT 
                        CONCAT(u.first_name, ' ', u.last_name) AS sales_rep,
                        o.name AS outlet_name,
                        poa.day_of_week AS day_assigned
                    FROM pjp_outlet_assignments poa
                    JOIN outlets o ON poa.outlet_id = o.outlet_id
                    JOIN users u ON poa.rep_id = u.user_id
                    JOIN pjp_schedules ps ON poa.rep_id = ps.rep_id AND poa.day_of_week = ps.day_of_week
                    WHERE o.status = 'Approved'
                """
                params = []
                if selected_rep_id:
                    query += " AND poa.rep_id = %s"
                    params.append(selected_rep_id)
                if selected_day:
                    query += " AND poa.day_of_week = %s"
                    params.append(selected_day)
                query += " ORDER BY u.first_name, u.last_name, poa.day_of_week, o.name"

                cursor.execute(query, params)
                assignments = cursor.fetchall()
                logger.info(f"Found {len(assignments)} assignments for rep_id={rep_id}, day={selected_day or 'all'}")

                if not assigned_days:
                    flash("No days assigned to the selected sales representative's PJP schedule", "info")
                    logger.info(f"No days assigned to rep {rep_id} in pjp_schedules")
                elif not assignments:
                    flash("No outlet assignments found for the selected filters", "info")
                    logger.info(f"No assignments found for rep {rep_id} with day {selected_day or 'all'}")

    except Error as e:
        logger.error(f"Database error in view_pjp: {str(e)}", exc_info=True)
        flash(f"Database error: {str(e)}", "error")
        return redirect(url_for('index'))
    except Exception as e:
        logger.error(f"Template or unexpected error in view_pjp: {str(e)}", exc_info=True)
        flash(f"Error: {str(e)}", "error")
        return redirect(url_for('index'))

    return render_template('view_pjp.html',
                         sales_reps=sales_reps,
                         assigned_days=assigned_days,
                         selected_rep_id=selected_rep_id,
                         selected_day=selected_day,
                         assignments=assignments,
                         current_user=current_user)


@app.route('/promotions', methods=['GET'])
@login_required
@requires_permission('promotions')
def view_promotions():
    today = datetime.now().date()
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Get all promotions with related product/category info
                cursor.execute("""
                    SELECT 
                        p.*,
                        pr.name as product_name,
                        c.name as category_name,
                        fpr.name as free_product_name,
                        fc.name as free_category_name
                    FROM promotions p
                    LEFT JOIN products pr ON p.product_id = pr.product_id
                    LEFT JOIN categories c ON p.category_id = c.category_id
                    LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                    LEFT JOIN categories fc ON p.free_category_id = fc.category_id
                    ORDER BY p.priority DESC, p.start_date DESC
                """)
                promotions = cursor.fetchall()

                # Get active promotions count
                cursor.execute("""
                    SELECT COUNT(*) as active_count
                    FROM promotions
                    WHERE start_date <= %s 
                    AND (end_date IS NULL OR end_date >= %s)
                """, (today, today))
                active_count = cursor.fetchone()['active_count']

        return render_template('list.html',
                            promotions=promotions,
                            active_count=active_count,
                            today=today)

    except Error as e:
        logger.error(f"Error fetching promotions: {str(e)}")
        flash('Failed to load promotions. Please try again.', 'error')
        return render_template('list.html',
                            promotions=[],
                            active_count=0,
                            today=today)

@returns_bp.route('/promotions/check/<int:order_id>/<int:order_item_id>/<int:total_pieces>')
@login_required
def check_promotion(order_id, order_item_id, total_pieces):
    with connect_to_db() as conn:
        with conn.cursor(dictionary=True) as cursor:
            cursor.execute("""
                SELECT parent_order_item_id
                FROM order_items
                WHERE order_item_id = %s AND is_free_item = 0
            """, (order_item_id,))
            parent_item = cursor.fetchone()
            parent_order_item_id = parent_item['parent_order_item_id'] if parent_item and parent_item['parent_order_item_id'] else order_item_id

            cursor.execute("""
                SELECT 
                    oi.order_item_id, 
                    oi.promotion_id,
                    p.min_quantity,
                    p.free_quantity
                FROM order_items oi
                LEFT JOIN promotions p ON oi.promotion_id = p.promotion_id
                WHERE oi.order_id = %s AND oi.is_free_item = 1 AND oi.parent_order_item_id = %s
            """, (order_id, parent_order_item_id))
            free_item = cursor.fetchone()
            if not free_item:
                return jsonify({'free_pieces_to_reverse': 0})

            cursor.execute("""
                SELECT total_pieces AS ordered_pieces
                FROM order_items
                WHERE order_item_id = %s
            """, (parent_order_item_id,))
            ordered_pieces = cursor.fetchone()['ordered_pieces'] or 0

            cursor.execute("""
                SELECT SUM(total_pieces) AS total_returned
                FROM returns
                WHERE order_id = %s AND product_id = (
                    SELECT product_id FROM order_items WHERE order_item_id = %s
                ) AND order_item_id != %s
            """, (order_id, parent_order_item_id, free_item['order_item_id']))
            total_returned = cursor.fetchone()['total_returned'] or 0

            net_pieces = ordered_pieces - (total_returned + total_pieces)
            min_quantity = free_item['min_quantity'] or 12
            free_quantity = free_item['free_quantity'] or 1
            free_pieces_granted = (ordered_pieces // min_quantity) * free_quantity
            free_pieces_eligible = (net_pieces // min_quantity) * free_quantity
            free_pieces_to_reverse = max(0, free_pieces_granted - free_pieces_eligible)

            cursor.execute("""
                SELECT SUM(quantity) AS total_free_pieces
                FROM stock_transactions
                WHERE order_id = %s AND order_item_id = %s AND is_promotional = 1 AND transaction_type = 'deduction'
            """, (order_id, free_item['order_item_id']))
            total_free_pieces = cursor.fetchone()['total_free_pieces'] or 0
            free_pieces_to_reverse = min(free_pieces_to_reverse, total_free_pieces)

            return jsonify({'free_pieces_to_reverse': free_pieces_to_reverse})

@app.route('/promotions/add', methods=['GET', 'POST'])
@login_required
@requires_permission('promotions')
def add_promotion():
    form = PromotionForm()
    
    if form.validate_on_submit():
        conn = None
        cursor = None
        try:
            conn = connect_to_db()
            conn.autocommit = False  # Start transaction
            cursor = conn.cursor()
            
            # Insert promotion
            cursor.execute("""
                INSERT INTO promotions (
                    name, description, discount_type, discount_percentage, discount_amount,
                    start_date, end_date, product_id, category_id, min_quantity,
                    free_quantity, free_product_id, free_category_id, priority
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                form.name.data,
                form.description.data,
                form.discount_type.data,
                form.discount_value.data if form.discount_type.data in ['percentage', 'category'] else None,
                form.discount_value.data if form.discount_type.data == 'fixed' else None,
                form.start_date.data,
                form.end_date.data,
                form.product_id.data if form.product_id.data != 0 else None,
                form.category_id.data if form.category_id.data != 0 else None,
                form.min_quantity.data,
                form.free_quantity.data,
                form.free_product_id.data if form.free_product_id.data != 0 else None,
                form.free_category_id.data if form.free_category_id.data != 0 else None,
                form.priority.data or 1  # Ensure default value
            ))
            promotion_id = cursor.lastrowid

            # Insert outlet type relationships
            if form.outlet_types.data:
                outlet_type_values = [(promotion_id, ot_id) for ot_id in form.outlet_types.data]
                cursor.executemany("""
                    INSERT INTO promotion_outlet_types (promotion_id, outlet_type_id)
                    VALUES (%s, %s)
                """, outlet_type_values)

            conn.commit()
            flash('Promotion added successfully!', 'success')
            return redirect(url_for('view_promotions'))

        except Error as e:
            if conn:
                conn.rollback()
            logger.error(f"Error adding promotion: {str(e)}", exc_info=True)
            flash(f'Failed to add promotion: {str(e)}', 'error')
        finally:
            if cursor:
                cursor.close()
            if conn:
                conn.close()
    
    return render_template('add_edit.html', form=form, action='Add')

@app.route('/get_promotions/<int:product_id>')
@login_required
@requires_permission('orders')
def get_promotions(product_id):
    """
    Retrieve all active promotions for a given product, including BTGTF and other types.
    """
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                cursor.execute("""
                    SELECT p.*, pr.name as product_name, 
                           fpr.name as free_product_name, fpr.sku_code as free_sku_code,
                           fpr.stock_quantity as free_stock_quantity
                    FROM promotions p
                    LEFT JOIN products pr ON p.product_id = pr.product_id
                    LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                    WHERE (p.product_id = %s OR p.free_product_id = %s)
                      AND p.start_date <= CURDATE()
                      AND (p.end_date IS NULL OR p.end_date >= CURDATE())
                    ORDER BY p.priority DESC, p.start_date DESC
                """, (product_id, product_id))
                promotions = cursor.fetchall()
                
                return jsonify([{
                    'promotion_id': p['promotion_id'],
                    'discount_type': p['discount_type'],
                    'discount_amount': p['discount_amount'] or 0,
                    'discount_percentage': p['discount_percentage'] or 0,
                    'min_quantity': p['min_quantity'],
                    'free_quantity': p['free_quantity'],
                    'free_product_id': p['free_product_id'],
                    'free_product_name': p['free_product_name'],
                    'free_sku_code': p['free_sku_code'],
                    'free_stock_quantity': p['free_stock_quantity'],
                    'stackable': p['stackable'],
                    'max_free_items': p['max_free_items']
                } for p in promotions])
    except Error as e:
        logger.error(f"Error fetching promotions: {str(e)}", exc_info=True)
        return jsonify({'error': 'Failed to fetch promotions'}), 500

@app.route('/promotions/edit/<int:promotion_id>', methods=['GET', 'POST'])
@login_required
@requires_permission('promotions')
def edit_promotion(promotion_id):
    form = PromotionForm()
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Get promotion details
                cursor.execute("""
                    SELECT * FROM promotions WHERE promotion_id = %s
                """, (promotion_id,))
                promotion = cursor.fetchone()
                
                if not promotion:
                    flash('Promotion not found', 'error')
                    return redirect(url_for('view_promotions'))
                
                if request.method == 'GET':
                    # Populate form fields
                    form.name.data = promotion['name']
                    form.description.data = promotion['description']
                    form.discount_type.data = promotion['discount_type']
                    
                    # Set discount value based on type
                    if promotion['discount_type'] in ['percentage', 'category']:
                        form.discount_value.data = float(promotion['discount_percentage'] or 0)
                    else:
                        form.discount_value.data = float(promotion['discount_amount'] or 0)
                    
                    form.start_date.data = promotion['start_date']
                    form.end_date.data = promotion['end_date']
                    form.product_id.data = promotion['product_id'] or 0
                    form.category_id.data = promotion['category_id'] or 0
                    form.min_quantity.data = promotion['min_quantity']
                    form.free_quantity.data = promotion['free_quantity']
                    form.free_product_id.data = promotion['free_product_id'] or 0
                    form.free_category_id.data = promotion['free_category_id'] or 0
                    form.priority.data = promotion['priority']
                    
                    # Get current outlet types
                    cursor.execute("""
                        SELECT outlet_type_id FROM promotion_outlet_types 
                        WHERE promotion_id = %s
                    """, (promotion_id,))
                    form.outlet_types.data = [row['outlet_type_id'] for row in cursor.fetchall()]
                
                if form.validate_on_submit():
                    # Prepare data for update
                    product_id = form.product_id.data if form.product_id.data != 0 else None
                    category_id = form.category_id.data if form.category_id.data != 0 else None
                    free_product_id = form.free_product_id.data if form.free_product_id.data != 0 else None
                    free_category_id = form.free_category_id.data if form.free_category_id.data != 0 else None
                    
                    # Update promotion
                    cursor.execute("""
                        UPDATE promotions SET
                            name = %s,
                            description = %s,
                            discount_type = %s,
                            discount_percentage = %s,
                            discount_amount = %s,
                            start_date = %s,
                            end_date = %s,
                            product_id = %s,
                            category_id = %s,
                            min_quantity = %s,
                            free_quantity = %s,
                            free_product_id = %s,
                            free_category_id = %s,
                            priority = %s
                        WHERE promotion_id = %s
                    """, (
                        form.name.data,
                        form.description.data,
                        form.discount_type.data,
                        form.discount_value.data if form.discount_type.data in ['percentage', 'category'] else None,
                        form.discount_value.data if form.discount_type.data == 'fixed' else None,
                        form.start_date.data,
                        form.end_date.data,
                        product_id,
                        category_id,
                        form.min_quantity.data,
                        form.free_quantity.data,
                        free_product_id,
                        free_category_id,
                        form.priority.data,
                        promotion_id
                    ))
                    
                    # Update outlet type relationships
                    cursor.execute("""
                        DELETE FROM promotion_outlet_types 
                        WHERE promotion_id = %s
                    """, (promotion_id,))
                    
                    if form.outlet_types.data:
                        outlet_type_values = [(promotion_id, ot_id) for ot_id in form.outlet_types.data]
                        cursor.executemany("""
                            INSERT INTO promotion_outlet_types (promotion_id, outlet_type_id)
                            VALUES (%s, %s)
                        """, outlet_type_values)
                    
                    conn.commit()
                    flash('Promotion updated successfully!', 'success')
                    return redirect(url_for('view_promotions'))
    
    except Error as e:
        conn.rollback()
        logger.error(f"Database error updating promotion: {str(e)}")
        flash('Failed to update promotion due to database error', 'error')
    except Exception as e:
        logger.error(f"Unexpected error updating promotion: {str(e)}")
        flash('An unexpected error occurred while updating promotion', 'error')
    
    return render_template('add_edit.html', form=form, action='Edit', promotion=promotion)

@app.route('/promotions/delete/<int:promotion_id>', methods=['POST'])
@login_required
@requires_permission('promotions')
def delete_promotion(promotion_id):
    try:
        with connect_to_db() as conn:
            with conn.cursor() as cursor:
                cursor.execute("DELETE FROM promotions WHERE promotion_id = %s", (promotion_id,))
                conn.commit()
                flash('Promotion deleted successfully', 'success')
    except Exception as e:
        logger.error(f"Error deleting promotion: {str(e)}")
        flash(f'Error deleting promotion: {str(e)}', 'error')
    
    return redirect(url_for('view_promotions'))


def generate_csv_report(promotions):
    output = io.StringIO()
    writer = csv.writer(output)
    
    writer.writerow([
        'Promotion ID', 'Name', 'Description', 'Type', 'Discount Value',
        'Start Date', 'End Date', 'Product', 'Product SKU', 'Category',
        'Min Quantity', 'Free Quantity', 'Free Product', 'Free Product SKU',
        'Free Category', 'Priority', 'Times Used', 'Items Sold', 'Total Discount'
    ])
    
    for p in promotions:
        discount_value = p['discount_amount'] if p['discount_type'] == 'fixed' else f"{p['discount_percentage']}%"
        start_date = p['start_date'].strftime('%B %d, %Y') if p['start_date'] else ''
        end_date = p['end_date'].strftime('%B %d, %Y') if p['end_date'] else ''
        total_discount = f"KES {float(p['total_discount'] or 0):,.2f}"
        
        writer.writerow([
            p['promotion_id'], p['name'], p['description'], p['discount_type'],
            discount_value, start_date, end_date, p['product_name'],
            p['product_sku'], p['category_name'], p['min_quantity'],
            p['free_quantity'], p['free_product_name'], p['free_product_sku'],
            p['free_category_name'], p['priority'], p['times_used'] or 0,
            p['items_sold'] or 0, total_discount
        ])
    
    output.seek(0)
    return Response(
        output,
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment;filename=promotion_report.csv"}
    )

@app.route('/promotions/report', methods=['GET'])
@login_required
@requires_permission('promotions')
def promotions_report():
    report_type = request.args.get('type', 'html')
    date_from = request.args.get('from')
    date_to = request.args.get('to')
    
    logger.debug(f"Starting promotions_report: report_type={report_type}, date_from={date_from}, date_to={date_to}")
    
    try:
        with connect_to_db() as conn:
            with conn.cursor(dictionary=True) as cursor:
                # Main promotions query
                query = """
                    SELECT 
                        p.*,
                        pr.name as product_name,
                        pr.sku_code as product_sku,
                        c.name as category_name,
                        fpr.name as free_product_name,
                        fpr.sku_code as free_product_sku,
                        fc.name as free_category_name,
                        COUNT(DISTINCT o.order_id) as times_used,
                        SUM(oi.quantity) as items_sold,
                        SUM(oi.discount_amount) as total_discount,
                        CASE 
                            WHEN p.start_date <= CURDATE() AND 
                                (p.end_date IS NULL OR p.end_date >= CURDATE()) 
                            THEN 1 ELSE 0 
                        END as is_active
                    FROM promotions p
                    LEFT JOIN products pr ON p.product_id = pr.product_id
                    LEFT JOIN categories c ON p.category_id = c.category_id
                    LEFT JOIN products fpr ON p.free_product_id = fpr.product_id
                    LEFT JOIN categories fc ON p.free_category_id = fc.category_id
                    LEFT JOIN order_items oi ON oi.promotion_id = p.promotion_id
                    LEFT JOIN orders o ON oi.order_id = o.order_id
                """
                
                where_clauses = []
                params = []
                
                if date_from:
                    where_clauses.append("p.start_date >= %s")
                    params.append(date_from)
                if date_to:
                    where_clauses.append("(p.end_date IS NULL OR p.end_date <= %s)")
                    params.append(date_to)
                
                if where_clauses:
                    query += " WHERE " + " AND ".join(where_clauses)
                
                query += """
                    GROUP BY p.promotion_id
                    ORDER BY p.start_date DESC, p.priority DESC
                """
                
                logger.debug(f"Executing query: {query} with params: {params}")
                cursor.execute(query, params)
                promotions = cursor.fetchall()
                
                # Process promotion data
                for p in promotions:
                    # Convert None to 0 for quantities
                    p['min_quantity'] = p.get('min_quantity', 0) or 0
                    p['free_quantity'] = p.get('free_quantity', 0) or 0
                    # Ensure numeric fields are properly typed
                    p['times_used'] = int(p['times_used']) if p['times_used'] else 0
                    p['items_sold'] = int(p['items_sold']) if p['items_sold'] else 0
                    p['total_discount'] = float(p['total_discount']) if p['total_discount'] else 0.0
                    p['is_active'] = bool(p['is_active'])
                    
                    logger.debug(f"Processed promotion {p['promotion_id']}: "
                               f"min_qty={p['min_quantity']}, "
                               f"free_qty={p['free_quantity']}, "
                               f"used={p['times_used']}")
                
                # Get summary statistics
                cursor.execute("""
                    SELECT 
                        COUNT(*) as total_promotions,
                        SUM(CASE WHEN start_date <= CURDATE() AND 
                            (end_date IS NULL OR end_date >= CURDATE()) THEN 1 ELSE 0 END) as active_promotions,
                        COALESCE(SUM(times_used), 0) as total_uses,
                        COALESCE(SUM(total_discount), 0) as total_discount_value
                    FROM (
                        SELECT 
                            p.promotion_id,
                            p.start_date,
                            p.end_date,
                            COUNT(DISTINCT o.order_id) as times_used,
                            SUM(oi.discount_amount) as total_discount
                        FROM promotions p
                        LEFT JOIN order_items oi ON oi.promotion_id = p.promotion_id
                        LEFT JOIN orders o ON oi.order_id = o.order_id
                        GROUP BY p.promotion_id
                    ) as promo_stats
                """)
                stats = cursor.fetchone()
                
                # Ensure all stats fields have values
                stats = {
                    'total_promotions': stats.get('total_promotions', 0),
                    'active_promotions': stats.get('active_promotions', 0),
                    'total_uses': stats.get('total_uses', 0),
                    'total_discount_value': stats.get('total_discount_value', 0.0)
                }
                logger.debug(f"Final stats: {stats}")

                if report_type == 'csv':
                    return generate_csv_report(promotions, date_from, date_to)
                
                logger.debug("Rendering promotions_report.html")
                return render_template('promotions_report.html',
                                    promotions=promotions,
                                    stats=stats,
                                    date_from=date_from,
                                    date_to=date_to)

    except Exception as e:
        logger.error(f"Error generating promotions report: {str(e)}", exc_info=True)
        flash('Failed to generate report. Please try again or contact support.', 'error')
        return redirect(url_for('view_promotions'))
    
@app.route('/manage_roles', methods=['GET', 'POST'])
@login_required
@requires_permission('settings')
def manage_roles():
    conn = connect_to_db()
    roles = []
    permissions = []
    role_permissions = []
    
    if conn:
        try:
            cursor = conn.cursor(dictionary=True)
            
            cursor.execute("SELECT role_id, role_name, description FROM roles ORDER BY role_name")
            roles = cursor.fetchall()
            
            cursor.execute("SELECT permission_id, permission_name, description FROM permissions ORDER BY permission_name")
            permissions = cursor.fetchall()
            
            cursor.execute("""
                SELECT rp.role_permission_id, r.role_id, r.role_name, p.permission_id, p.permission_name
                FROM role_permissions rp
                JOIN roles r ON rp.role_id = r.role_id
                JOIN permissions p ON rp.permission_id = p.permission_id
                ORDER BY r.role_name, p.permission_name
            """)
            role_permissions = cursor.fetchall()
            
            if request.method == 'POST':
                role_id = request.form.get('role_id')
                permission_id = request.form.get('permission_id')
                action = request.form.get('action')
                
                if action == 'add':
                    if not role_id or not permission_id:
                        flash("Please select both role and permission", "error")
                    else:
                        cursor.execute("""
                            INSERT INTO role_permissions (role_id, permission_id)
                            VALUES (%s, %s)
                        """, (role_id, permission_id))
                        conn.commit()
                        flash("Permission assigned successfully", "success")
                
                elif action == 'remove':
                    role_permission_id = request.form.get('role_permission_id')
                    cursor.execute("DELETE FROM role_permissions WHERE role_permission_id = %s", (role_permission_id,))
                    conn.commit()
                    flash("Permission removed successfully", "success")
                
                # Sync all permissions to Admin role (role_id = 1, adjust if different)
                admin_role_id = 1  # Adjust based on your Admin role ID
                if role_id == str(admin_role_id) or action:  # Trigger sync on any change or Admin action
                    cursor.execute("SELECT permission_id FROM permissions")
                    all_permissions = [row[0] for row in cursor.fetchall()]
                    cursor.execute("SELECT permission_id FROM role_permissions WHERE role_id = %s", (admin_role_id,))
                    current_permissions = [row[0] for row in cursor.fetchall()]
                    for perm_id in all_permissions:
                        if perm_id not in current_permissions:
                            cursor.execute("""
                                INSERT INTO role_permissions (role_id, permission_id)
                                VALUES (%s, %s)
                            """, (admin_role_id, perm_id))
                    conn.commit()
                    flash("Admin role synced with all permissions", "success")

        except Exception as e:
            logger.error(f"Error managing roles: {str(e)}")
            flash(f"Error: {str(e)}", "error")
            conn.rollback()
        finally:
            cursor.close()
            conn.close()
    
    return render_template('manage_roles.html', 
                         roles=roles, 
                         permissions=permissions, 
                         role_permissions=role_permissions)

# Register Blueprint
app.register_blueprint(stock_bp)
app.register_blueprint(order_bp)
app.register_blueprint(returns_bp)

if __name__ == '__main__':
    app.debug = True
    app.run()