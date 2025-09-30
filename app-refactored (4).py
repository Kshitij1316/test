import os
import json
import logging
import time
import asyncio
from datetime import datetime, timedelta
from urllib.parse import parse_qs, urlparse

import streamlit as st
import pandas as pd
import dotenv
import google.generativeai as genai
import msal
import requests
from flask import Flask, request, jsonify
from flask_cors import CORS
from bson import ObjectId

from auth import (
    init_auth, is_authenticated, get_google_auth_url, 
    handle_auth_callback, get_user_name, logout, log_sign_in_attempt
)
from outlook_auth import (
    init_outlook_auth, get_outlook_auth_url, handle_outlook_callback,
    is_outlook_authenticated, get_outlook_email, get_outlook_name,
    load_code_verifier, load_outlook_token, outlook_logout
)
from personalised_email import (
    product_database, generate_email_for_single_lead_with_custom_prompt,
    get_product_details, FOLLOWUP_PROMPTS, subject_style, body_style
)
from mongodb_client import (
    save_enriched_data, save_generated_emails, collection,
    generated_emails_collection, lead_exists, delete_lead_by_id,
    delete_email_by_id, get_signature, save_signature,
    scheduled_emails_collection, fetch_enriched_leads, fetch_generated_emails
)
from outlook_sender import prepare_outlook_email_payloads, OutlookSender
from people_search import get_people_search_results
from people_enrich import get_people_data
from mail_generation import EmailGenerationPipeline
from email_sender import EmailSender, prepare_email_payloads

# Initialize Flask app
app = Flask(__name__)
CORS(app)

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Load environment variables
dotenv.load_dotenv()

# Initialize authentication
init_auth()
init_outlook_auth()

# Set page config
st.set_page_config(page_title="LeadX", layout="wide")

# Example: Accessing secrets from .streamlit/secrets.toml
apollo_api_key = st.secrets["APOLLO_API_KEY"]
gemini_api_key = st.secrets["GEMINI_API_KEY"]
google_client_id = st.secrets["GOOGLE_CLIENT_ID"]
redirect_uri = st.secrets["REDIRECT_URI"]
google_client_secret = st.secrets["GOOGLE_CLIENT_SECRET"]
google_project_id = st.secrets["GOOGLE_PROJECT_ID"]

# Azure AD configuration
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
TENANT_ID = os.getenv("TENANT_ID")
REDIRECT_URI = os.getenv("REDIRECT_URI")

# Microsoft Graph API endpoints
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["User.Read"]

class AuthenticationManager:
    """
    Manages authentication-related functionalities for the application.
    """
    def __init__(self, client_id, authority, client_secret, redirect_uri, scope):
        """
        Initializes the AuthenticationManager with Azure AD configurations.
        
        Args:
            client_id (str): The client ID of the application.
            authority (str): The authority URL for Azure AD.
            client_secret (str): The client secret of the application.
            redirect_uri (str): The redirect URI for the application.
            scope (list): The scopes required for the application.
        """
        self.client_id = client_id
        self.authority = authority
        self.client_secret = client_secret
        self.redirect_uri = redirect_uri
        self.scope = scope
    
    def init_msal_app(self):
        """
        Initializes the MSAL confidential client application.
        
        Returns:
            msal.ConfidentialClientApplication: The MSAL confidential client application.
        """
        return msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret
        )
    
    def get_auth_url(self):
        """
        Generates the authorization URL for Azure AD.
        
        Returns:
            str: The authorization URL.
        """
        return f"{self.authority}/oauth2/v2.0/authorize?client_id={self.client_id}&response_type=code&redirect_uri={self.redirect_uri}&scope={' '.join(self.scope)}"
    
    def get_token_from_code(self, code):
        """
        Acquires a token from the authorization code.
        
        Args:
            code (str): The authorization code.
        
        Returns:
            dict: The token result.
        """
        app = self.init_msal_app()
        result = app.acquire_token_by_authorization_code(
            code,
            scopes=self.scope,
            redirect_uri=self.redirect_uri
        )
        return result
    
    def get_user_info(self, access_token):
        """
        Retrieves user information from the Microsoft Graph API.
        
        Args:
            access_token (str): The access token.
        
        Returns:
            dict: The user information.
        """
        headers = {'Authorization': f'Bearer {access_token}'}
        response = requests.get('https://graph.microsoft.com/v1.0/me', headers=headers)
        return response.json()

auth_manager = AuthenticationManager(CLIENT_ID, AUTHORITY, CLIENT_SECRET, REDIRECT_URI, SCOPE)

def get_user_email():
    """
    Get the email of the currently authenticated user.
    
    Returns:
        str: The email address of the user, or None if not authenticated.
    """
    if is_outlook_authenticated():
        return get_outlook_email()
    elif is_authenticated():
        return st.session_state.get('user_email')
    return None

def handle_auth_flow():
    """
    Handle the authentication flow.
    """
    query_params = st.query_params
    if 'code' in query_params:
        code = query_params['code']
        if 'state' in query_params and str(query_params['state']).startswith('outlook_auth'):
            user_info = handle_outlook_callback(code)
        else:
            user_info = handle_auth_callback(code)
        if user_info:
            st.query_params.clear()
            st.rerun()
        else:
            st.error("Authentication failed. Please try again.")
            st.stop()
    else:
        st.title("Welcome to LeadX")
        st.write("Please sign in with your account to continue.")
        
        login_container = st.container()
        
        with login_container:
            col1, col2 = st.columns(2)
            
            with col1:
                try:
                    auth_url = get_google_auth_url()
                    if auth_url:
                        logger.info("Successfully generated Google auth URL")
                        log_sign_in_attempt()
                        st.markdown(f'<a href="{auth_url}" target="_blank"><button style="background-color: #4285F4; color: white; padding: 10px 20px; border: none; border-radius: 4px; cursor: pointer; width: 100%;">Sign in with Google</button></a>', unsafe_allow_html=True)
                    else:
                        logger.error("Failed to generate Google auth URL - URL is None")
                        st.error("Failed to generate Google authentication URL.")
                except Exception as e:
                    logger.error(f"Error generating Google auth URL: {str(e)}", exc_info=True)
                    st.error(f"Google authentication error: {str(e)}")
            
            with col2:
                try:
                    outlook_auth_url = get_outlook_auth_url()
                    if outlook_auth_url:
                        logger.info("Successfully generated Outlook auth URL")
                        parsed = urlparse(outlook_auth_url)
                        qs = parse_qs(parsed.query)
                        state = qs.get('state', [None])[0]
                        if state:
                            st.session_state['outlook_auth_state'] = state
                            code_verifier = load_code_verifier(state)
                            st.session_state['outlook_code_verifier'] = code_verifier
                        st.markdown(f'<a href="{outlook_auth_url}" target="_blank"><button style="background-color: #0078D4; color: white; padding: 10px 20px; border: none; border-radius: 4px; cursor: pointer; width: 100%;">Sign in with Outlook</button></a>', unsafe_allow_html=True)
                    else:
                        logger.error("Failed to generate Outlook auth URL - URL is None")
                        st.error("Failed to generate Outlook authentication URL.")
                except Exception as e:
                    logger.error(f"Error generating Outlook auth URL: {str(e)}", exc_info=True)
                    st.error(f"Outlook authentication error: {str(e)}")
        
        st.stop()

def generate_email_for_multiple_leads(leads, product_details_str):
    """
    Generate personalized emails for multiple leads.
    
    Args:
        leads (list): A list of lead dictionaries.
        product_details_str (str): A string representation of product details.
    
    Returns:
        list: A list of generated email dictionaries.
    """
    generated_emails = []
    for lead in leads:
        try:
            email = generate_email_for_single_lead_with_custom_prompt(lead, product_details_str)
            generated_emails.append(email)
        except Exception as e:
            logger.error(f"Error generating email for lead {lead.get('email')}: {str(e)}")
            generated_emails.append({'subject': '[No subject generated]', 'body': '[No body generated]'})
    return generated_emails

@app.route('/api/generate-email', methods=['POST'])
def generate_email():
    """
    API endpoint to generate personalized emails for a list of leads.
    
    Receives a list of leads and a product name, retrieves product details,
    generates emails for each lead, and returns the generated emails with statistics.
    
    Returns:
        jsonify: A JSON response containing the generated emails and statistics.
    """
    try:
        data = request.get_json()
        leads = data.get('leads', [])
        product = data.get('product', '')
        
        logging.info(f"Received email generation request for {len(leads)} leads and product: {product}")
        
        if not leads or not product:
            logging.error("Missing required fields in request")
            return jsonify({'error': 'Missing required fields'}), 400
        
        product_details = product_database.get(product.lower())
        if not product_details:
            logging.error(f"Invalid product requested: {product}")
            return jsonify({'error': 'Invalid product'}), 400
        
        product_details_str = json.dumps(product_details)
        
        logging.info("Starting email generation process")
        generated_emails = generate_email_for_multiple_leads(leads, product_details_str)
        
        success_count = sum(1 for email in generated_emails if email.get('subject') != '[No subject generated]' and email.get('body') != '[No body generated]')
        failure_count = len(generated_emails) - success_count
        logging.info(f"Email generation completed. Success: {success_count}, Failed: {failure_count}, Total: {len(generated_emails)}")
        
        return jsonify({
            'emails': generated_emails,
            'stats': {
                'total': len(generated_emails),
                'successful': success_count,
                'failed': failure_count
            }
        })
        
    except Exception as e:
        logging.error(f"Error in generate-email endpoint: {str(e)}")
        return jsonify({'error': str(e)}), 500

@app.route('/delete_lead', methods=['POST'])
def delete_lead():
    """
    API endpoint to delete a lead by ID.
    
    Receives a lead ID and user email, and attempts to delete the lead from the database.
    
    Returns:
        jsonify: A JSON response indicating the success or failure of the deletion.
    """
    try:
        data = request.get_json()
        lead_id = data.get('lead_id')
        user_email = get_user_email()
        
        if not lead_id or not user_email:
            return jsonify({'error': 'Missing lead_id or user_email'}), 400
            
        success = delete_lead_by_id(lead_id, user_email)
        
        if success:
            return jsonify({'message': 'Lead deleted successfully'}), 200
        else:
            return jsonify({'error': 'Failed to delete lead'}), 404
            
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/delete_email', methods=['POST'])
def delete_email():
    """
    API endpoint to delete an email by ID.
    
    Receives an email ID and user email, and attempts to delete the email from the database.
    
    Returns:
        jsonify: A JSON response indicating the success or failure of the deletion.
    """
    try:
        data = request.get_json()
        email_id = data.get('email_id')
        user_email = get_user_email()
        
        if not email_id or not user_email:
            return jsonify({'error': 'Missing email_id or user_email'}), 400
            
        success = delete_email_by_id(email_id, user_email)
        
        if success:
            return jsonify({'message': 'Email deleted successfully'}), 200
        else:
            return jsonify({'error': 'Failed to delete email'}), 404
            
    except Exception as e:
        return jsonify({'error': str(e)}), 500

class MongoJSONEncoder(json.JSONEncoder):
    """
    JSON encoder for handling MongoDB ObjectId.
    """
    def default(self, obj):
        """
        Override default method to serialize ObjectId to string.
        
        Args:
            obj: The object to serialize.
        
        Returns:
            str: The string representation of ObjectId, or the default serialization.
        """
        if isinstance(obj, ObjectId):
            return str(obj)
        return super().default(obj)

def save_generated_emails_locally(emails, user_email):
    """
    Save generated emails to a local JSON file.
    
    Args:
        emails (list): A list of generated email dictionaries.
        user_email (str): The email address of the user.
    
    Returns:
        str: The filename of the saved emails, or None if saving fails.
    """
    try:
        if not os.path.exists('emails'):
            os.makedirs('emails')
            
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"emails/{user_email.replace('@', '_at_')}_{timestamp}.json"
        
        with open(filename, 'w') as f:
            json.dump(emails, f, indent=2)
            
        return filename
    except Exception as e:
        print(f"Error saving emails locally: {str(e)}")
        return None

def load_latest_generated_emails(user_email):
    """
    Load the most recent generated emails for a user.
    
    Args:
        user_email (str): The email address of the user.
    
    Returns:
        list: A list of generated email dictionaries, or None if loading fails.
    """
    try:
        email_files = [f for f in os.listdir('emails') if f.startswith(user_email.replace('@', '_at_'))]
        
        if not email_files:
            return None
            
        latest_file = sorted(email_files)[-1]
        
        with open(f'emails/{latest_file}', 'r') as f:
            return json.load(f)
    except Exception as e:
        print(f"Error loading emails: {str(e)}")
        return None

def main():
    """
    Main function to run the Streamlit application.
    """
    if 'user_info' not in st.session_state:
        st.session_state['user_info'] = None
    if 'auth_checked' not in st.session_state:
        st.session_state.auth_checked = False
    if 'show_signature_form' not in st.session_state:
        st.session_state.show_signature_form = False

    if 'code' in st.query_params:
        code = st.query_params['code']
        if 'state' in st.query_params and str(st.query_params['state']).startswith('outlook_auth'):
            state = st.query_params['state']
            code_verifier = load_code_verifier(state)
            if not code_verifier:
                st.error("Outlook authentication failed: code verifier missing or expired. Please try signing in again.")
                st.query_params.clear()
                st.stop()
            
            outlook_token = load_outlook_token()
            if not outlook_token:
                st.warning("No Outlook token found. You may need to sign in again after authentication.")
            
            user_info = handle_outlook_callback(code)
            if user_info:
                st.query_params.clear()
                st.success("Outlook authentication successful!")
                st.rerun()
            else:
                st.error("Failed to authenticate with Outlook. Please try again.")
                st.stop()
        else:
            from auth import handle_auth_callback, load_google_token
            user_info = handle_auth_callback(code)
            credentials = load_google_token()
            if not credentials:
                st.error("Google authentication failed: token file missing or expired. Please try signing in again.")
                st.query_params.clear()
                st.stop()
            if user_info:
                st.session_state.user_info = user_info
                st.query_params.clear()
                st.success("Google authentication successful!")
                st.rerun()
            else:
                st.error("Failed to authenticate with Google. Please try again.")
                st.stop()

    from outlook_auth import load_outlook_token, is_outlook_authenticated
    from auth import load_google_token, is_authenticated
    outlook_token = load_outlook_token()
    google_token = load_google_token()
    outlook_ok = is_outlook_authenticated() and outlook_token is not None and 'access_token' in outlook_token
    google_ok = is_authenticated() and google_token is not None and st.session_state.get('user_info') is not None

    if not (google_ok or outlook_ok) or st.session_state.get("force_sign_in", False):
        st.session_state["force_sign_in"] = False
        handle_auth_flow()
        st.session_state['auth_checked'] = True
        st.stop()

    st.session_state['auth_checked'] = True

    st.title("LeadX- Discover, Enrich, Engage")
    from outlook_auth import get_outlook_name
    from auth import get_user_name, is_authenticated
    if is_authenticated() and st.session_state.get('user_info'):
        name = get_user_name()
        st.write(f"Welcome, {name if name else 'Google User'}")
    elif is_outlook_authenticated():
        name = get_outlook_name()
        st.write(f"Welcome, {name if name else 'Outlook User'}")
    else:
        st.error("Authentication error. Please sign in again.")
        st.session_state["force_sign_in"] = True
        st.rerun()

    with st.sidebar:
        if is_authenticated():
            name = get_user_name()
            st.write(f"Signed in as: {name if name else 'Google User'}")
            st.write(f"Email: {get_user_email()}")
            if st.button("My account", key="user_panel_btn_google"):
                st.session_state['show_user_panel'] = True
            if st.button("Logout", key="sidebar_logout_btn_google"):
                st.session_state.user_info = None
                if 'credentials' in st.session_state:
                    st.session_state.credentials = None
                if 'gmail_service' in st.session_state:
                    st.session_state.gmail_service = None
                import os
                if os.path.exists('token.pickle'):
                    os.remove('token.pickle')
                if os.path.exists('google_token.pkl'):
                    os.remove('google_token.pkl')
                st.session_state['auth_checked'] = False
                st.rerun()
        elif is_outlook_authenticated():
            from outlook_auth import get_outlook_name, outlook_logout
            name = get_outlook_name()
            st.write(f"Signed in as: {name if name else 'Outlook User'}")
            st.write(f"Email: {get_outlook_email()}")
            if st.button("My account", key="user_panel_btn_outlook"):
                st.session_state['show_user_panel'] = True
            if st.button("Logout", key="sidebar_logout_btn_outlook"):
                outlook_logout()
                import os
                if os.path.exists('outlook_token.pkl'):
                    os.remove('outlook_token.pkl')
                st.session_state['auth_checked'] = False
                st.rerun()

    if 'search_results' not in st.session_state:
        st.session_state.search_results = None
    if 'enriched_data' not in st.session_state:
        st.session_state.enriched_data = None
    if 'search_completed' not in st.session_state:
        st.session_state.search_completed = False
    if 'enrichment_completed' not in st.session_state:
        st.session_state.enrichment_completed = False
    if 'product_details' not in st.session_state:
        st.session_state.product_details = None
    if 'mail_generation_completed' not in st.session_state:
        st.session_state.mail_generation_completed = False
    if 'generated_emails' not in st.session_state:
        st.session_state.generated_emails = []
    if 'email_sending_completed' not in st.session_state:
        st.session_state.email_sending_completed = False
    if 'email_sending_results' not in st.session_state:
        st.session_state.email_sending_results = None
    if 'selected_leads' not in st.session_state:
        st.session_state.selected_leads = set()

    PRODUCTS = [
        "Parchaa",
        "PredCo",
        "InvestorBase",
        "Sankalpam",
        "Opticall",
        "IndikaAI",
        "Flexibench",
        "InspireAI",
        "Insituate",
        "ChoiceAI"
    ]

    sidebar_options = [
        "People Search",
        "People Enrichment",
        "Mail Generation",
        "Send Emails",
        "Add Signature"
    ]
    selected_tab = st.sidebar.radio("Navigation", sidebar_options)

    if st.session_state.get('show_user_panel', False):
        st.title("User Panel: Database Viewer")
        user_email = get_user_email()
        st.header("Your Enriched Leads")
        enriched_df = fetch_enriched_leads(user_email)
        if enriched_df is not None and not enriched_df.empty:
            st.dataframe(enriched_df)
        else:
            st.info("No enriched leads found for your account.")
        st.header("Your Generated Emails")
        emails_df = fetch_generated_emails(user_email)
        if emails_df is not None and not emails_df.empty:
            st.dataframe(emails_df)
        else:
            st.info("No generated emails found for your account.")
        if st.button("Back to Main App", key="back_to_main"):
            st.session_state['show_user_panel'] = False
            if is_outlook_authenticated() is False and get_outlook_email() is None:
                st.session_state["force_sign_in"] = True
            st.rerun()
        st.stop()

    elif selected_tab == "People Search":
        st.title("People Search")
        tab1, tab2 = st.tabs(["People Search by Job Title", "People Search by Organization"])

        with tab1:
            with st.form("search_form_people_search"):
                with st.expander("Job Titles", expanded=True):
                    titles_input = st.text_input(
                        "Job Titles ",
                        help="Enter job titles separated by commas"
                    )
                    include_similar_titles = st.checkbox(
                        "Include Similar Titles",
                        value=False,
                        help="Include people with similar job titles in the search results"
                    )
                with st.expander("Location"):
                    locations_input = st.text_input(
                        "Locations (comma-separated)",
                        value="India",
                        help="Enter locations separated by commas"
                    )
                with st.expander("Industry"):
                    industries = [
                        "Accounting", "Agriculture", "Airlines/Aviation", "Alternative Dispute Resolution",
                        "Alternative Medicine", "Animation", "Apparel & Fashion", "Architecture & Planning",
                        "Arts & Crafts", "Automotive", "Aviation & Aerospace", "Banking", "Biotechnology",
                        "Broadcast Media", "Building Materials", "Business Supplies & Equipment", "Capital Markets",
                        "Chemicals", "Civic & Social Organization", "Civil Engineering", "Commercial Real Estate",
                        "Computer & Network Security", "Computer Games", "Computer Hardware", "Computer Networking",
                        "Computer Software", "Construction", "Consumer Electronics", "Consumer Goods",
                        "Consumer Services", "Cosmetics", "Dairy", "Defense & Space", "Design", "E-Learning",
                        "Education Management", "Electrical/Electronic Manufacturing", "Entertainment",
                        "Environmental Services", "Events Services", "Executive Office", "Facilities Services",
                        "Farming", "Financial Services", "Fine Art", "Fishery", "Food & Beverages",
                        "Food Production", "Fund-Raising", "Furniture", "Gambling & Casinos",
                        "Glass, Ceramics & Concrete", "Government Administration", "Government Relations",
                        "Graphic Design", "Health, Wellness & Fitness", "Higher Education",
                        "Hospital & Health Care", "Hospitality", "Human Resources", "Import & Export",
                        "Individual & Family Services", "Industrial Automation", "Information Services",
                        "Information Technology & Services", "Insurance", "International Affairs",
                        "International Trade & Development", "Internet", "Investment Banking",
                        "Investment Management", "Judiciary", "Law Enforcement", "Law Practice",
                        "Legal Services", "Legislative Office", "Leisure, Travel & Tourism", "Libraries",
                        "Logistics & Supply Chain", "Luxury Goods & Jewelry", "Machinery",
                        "Management Consulting", "Maritime", "Market Research", "Marketing & Advertising",
                        "Mechanical or Industrial Engineering", "Media Production", "Medical Devices",
                        "Medical Practice", "Mental Health Care", "Military", "Mining & Metals",
                        "Motion Pictures & Film", "Museums & Institutions", "Music", "Nanotechnology",
                        "Newspapers", "Nonprofit Organization Management", "Oil & Energy", "Online Media",
                        "Outsourcing/Offshoring", "Package/Freight Delivery", "Packaging & Containers",
                        "Paper & Forest Products", "Performing Arts", "Pharmaceuticals", "Philanthropy",
                        "Photography", "Plastics", "Political Organization", "Primary/Secondary Education",
                        "Printing", "Professional Training & Coaching", "Program Development",
                        "Public Policy", "Public Relations & Communications", "Public Safety",
                        "Publishing", "Railroad Manufacture", "Ranching", "Real Estate",
                        "Recreational Facilities & Services", "Religious Institutions",
                        "Renewables & Environment", "Research", "Restaurants", "Retail",
                        "Security & Investigations", "Semiconductors", "Shipbuilding",
                        "Sporting Goods", "Sports", "Staffing & Recruiting", "Supermarkets",
                        "Telecommunications", "Textiles", "Think Tanks", "Tobacco",
                        "Translation & Localization", "Transportation/Trucking/Railroad",
                        "Utilities", "Venture Capital & Private Equity", "Veterinary",
                        "Warehousing", "Wholesale", "Wine & Spirits", "Wireless",
                        "Writing & Editing"
                    ]
                    selected_industries = st.multiselect(
                        "Select Industries",
                        options=industries,
                        help="Select one or more industries to filter by"
                    )
                results_count = st.number_input(
                    "Results (number of people to fetch)",
                    min_value=1,
                    max_value=250,
                    value=5,
                    help="Number of people search results to return"
                )
                per_page = st.number_input(
                    "Results per page",
                    min_value=1,
                    max_value=100,
                    value=1,
                    help="Number of results to fetch per page from the API (pagination)"
                )
                submitted = st.form_submit_button("Search")
            if submitted:
                titles = [title.strip() for title in titles_input.split(",")]
                locations = [location.strip() for location in locations_input.split(",")]
                industries = selected_industries
                with st.spinner("Searching..."):
                    results = get_people_search_results(
                        person_titles=titles,
                        include_similar_titles=include_similar_titles,
                        person_locations=locations,
                        company_names=[],
                        company_locations=locations,
                        company_industries=industries,
                        per_page=per_page,
                        page=results_count // per_page + (1 if results_count % per_page > 0 else 0)
                    )
                    if results and isinstance(results, list) and len(results) > 0:
                        print("\n[DEBUG] Search Results Structure:")
                        print(f"Number of results: {len(results)}")
                        print(f"First result structure: {json.dumps(results[0], indent=2)}")
                        
                        st.session_state.search_results = results
                        st.session_state.search_completed = True
                        try:
                            structured_results = []
                            for result in results:
                                structured_result = {
                                    'ID': result.get('id', 'N/A'),
                                    'Name': f"{result.get('first_name', '')} {result.get('last_name', '')}".strip() or 'N/A',
                                    'Title': result.get('title', 'N/A'),
                                    'Email': result.get('email', 'N/A'),
                                    'Email Status': result.get('email_status', 'N/A'),
                                    'LinkedIn URL': result.get('linkedin_url', 'N/A'),
                                    'Organization': result.get('organization_name', 'N/A'),
                                    'Location': result.get('present_raw_address', 'N/A'),
                                    'City': result.get('city', 'N/A'),
                                    'State': result.get('state', 'N/A'),
                                    'Country': result.get('country', 'N/A')
                                }
                                structured_results.append(structured_result)
                            
                            df = pd.DataFrame(structured_results)
                            if not df.empty:
                                st.subheader("Search Results")
                                st.dataframe(df, use_container_width=True)
                                csv = df.to_csv(index=False)
                                st.download_button(
                                    label="Download Search Results as CSV",
                                    data=csv,
                                    file_name="apollo_search_results.csv",
                                    mime="text/csv"
                                )
                                st.write(f"Total results: {len(results)}")
                                st.success("Search completed! Proceed to the Enrichment tab to enrich these profiles.")
                            else:
                                st.info("No tabular data to display. Raw results:")
                                st.write(results)
                        except Exception as e:
                            st.error(f"Error displaying results as table: {e}")
                            st.info("Raw results:")
                            st.write(results)
                    else:
                        st.warning("No results found. Try adjusting your search criteria.")

        with tab2:
            with st.form("org_search_form"):
                st.subheader("Search Organization")
                org_domain = st.text_input("Organization Domain", help="e.g. panscience.xyz")
                org_name = st.text_input("Organization Name", help="e.g. PanScience Innovations")
                org_submitted = st.form_submit_button("Search Organization")
            if org_submitted:
                org_payload = {
                    "q_organization_domains_list": [org_domain] if org_domain else [],
                    "q_organization_names_list": [org_name] if org_name else [],
                    "page": 1,
                    "per_page": 1
                }
                apollo_org_url = "https://api.apollo.io/api/v1/mixed_companies/search"
                headers = {
                    "Content-Type": "application/json",
                    "Cache-Control": "no-cache",
                    "X-Api-Key": st.