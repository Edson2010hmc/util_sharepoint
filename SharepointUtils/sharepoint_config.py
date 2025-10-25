import requests

from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.authentication_context import AuthenticationContext

import warnings
import contextlib
from urllib3.exceptions import InsecureRequestWarning

class SharepointConfig:
    """
    Configuration class for managing SharePoint application settings.
    It encapsulates the necessary data for authentication, context creation,
    token management, and sending HTTP requests to SharePoint.
    """

    RESOURCE = "00000003-0000-0ff1-ce00-000000000000"

    def __init__(self, domain: str, client_id: str, client_secret: str, team_name: str, tenant_id: str):
        """
        Initializes the SharePoint configuration with the required parameters.

        :param domain: The domain of the SharePoint site (e.g., "mycompany.sharepoint.com").
        :param client_id: The client ID for authentication.
        :param client_secret: The client secret for authentication.
        :param team_name: The name of the team (site) on SharePoint.
        :param tenant_id: The tenant ID of the organization.
        """
        self.domain = domain
        self._tenant_id = tenant_id
        self._client_id = client_id
        self._client_secret = client_secret
        self.team_name = team_name
        self.token = None
        self.context = None
        self.request_session = None


    @contextlib.contextmanager
    def no_ssl_verification(self):
        """
        Context manager to temporarily disable SSL verification 
        and suppress SSL-related warnings in requests made with the requests library.
        """
        
        # Stores the original merge_environment_settings function
        old_merge_environment_settings = requests.Session.merge_environment_settings
        
        # Set to store the opened HTTP adapters
        opened_adapters = set()

        def merge_environment_settings(self, url, proxies, stream, verify, cert):
            """
            Overridden function to modify request environment settings.
            Here, we disable SSL verification and proxies.
            """
            # Adds the HTTP adapter used for the URL to the set of opened adapters
            opened_adapters.add(self.get_adapter(url))

            # Retrieves the original environment settings
            settings = old_merge_environment_settings(self, url, proxies, stream, verify, cert)
            
            # Disables SSL verification
            settings['verify'] = False
            
            # Removes any configured proxies
            settings['proxies'] = {'http': '', 'http': ''}
            
            # Returns the modified settings
            return settings

        # Temporarily replaces the merge_environment_settings function in requests.Session
        requests.Session.merge_environment_settings = merge_environment_settings

        try:
            # Suppresses warnings related to disabling SSL verification
            with warnings.catch_warnings():
                warnings.simplefilter('ignore', InsecureRequestWarning)
                
                # Pauses the execution of the context manager and executes the user's code
                yield
        finally:
            # Restores the original merge_environment_settings function
            requests.Session.merge_environment_settings = old_merge_environment_settings

            # Closes any opened HTTP adapters to ensure the effects of verify=False do not persist
            for adapter in opened_adapters:
                try:
                    adapter.close()
                except:
                    # Ignores any exceptions when trying to close the adapters
                    pass


    def config_request(self, request):
        """
        Configures HTTP requests to SharePoint by disabling SSL verification
        and setting up proxies.
        """
        proxies = {'http': '', 'https': ''}
        request.verify = False
        request.proxies = proxies
        request.trust_env = False

    @property
    def sharepoint_url(self) -> str:
        """
        Returns the base URL of the SharePoint site.
        """
        return f"https://{self.domain}/teams/{self.team_name}"

    @property
    def relative_url(self) -> str:
        """
        Returns the relative URL for the shared documents library.
        """
        return f"/teams/{self.team_name}/Shared Documents/"

    @property
    def tenant_id(self) -> str:
        """
        Returns the tenant ID.
        """
        return self._tenant_id

    @property
    def resource(self) -> str:
        """
        Returns the resource ID (SharePoint constant).
        """
        return self.RESOURCE

    def get_token(self):
        """
        Retrieves an OAuth2 access token for SharePoint authentication.
        """
        base_token_url = 'https://accounts.accesscontrol.windows.net'
        url = f'{base_token_url}/{self.tenant_id}/tokens/OAuth/2'
        data = {
            'grant_type': 'client_credentials',
            'client_id': f'{self._client_id}@{self.tenant_id}',
            'client_secret': self._client_secret,
            'resource': f'{self.resource}/{self.domain}@{self.tenant_id}',
        }

        response = requests.post(url, data=data)
        if response.status_code != 200:
            raise LookupError(f'{response.status_code}\n{response.text}')

        token_jwt = response.json().get('access_token')
        token_type = response.json().get('token_type')

        self.token = Token(token_type, token_jwt)
        return self.token

    def set_context(self):
        """
        Creates and sets up the SharePoint client context for executing operations.
        """
        auth_ctx = AuthenticationContext(self.sharepoint_url)
        auth_ctx.with_access_token(self.get_token)

        ctx = ClientContext(self.sharepoint_url, auth_context=auth_ctx)

        # ctx.before_execute(self.config_request, once=False)
        # ctx.before_query_execute(self.config_request, once=False)

        self.context = ctx
        return ctx

    def test_connection(self):
        """
        Tests the connection to SharePoint by loading basic site information.
        """
        web = self.context.web  # Object to access SharePoint site information
        self.context.load(web)
        self.context.execute_query()

        print("Connection to SharePoint is working!")
        print(f"Site title: {web.properties['Title']}")

    def get_request_session(self):
        """
        Generates and returns an HTTP session configured for sending requests to SharePoint.
        """
        if not self.token:
            self.token = self.get_token()

        headers = {
            "Authorization": f"Bearer {self.token.accessToken}",
            "Accept": "application/json",
        }

        proxies = {'http': '', 'https': ''}

        if not self.request_session:
            rs = requests.Session()
            rs.verify = False
            rs.proxies.update(proxies)
            rs.headers.update(headers)
            rs.trust_env = False

            self.request_session = rs
            return self.request_session
        else:
            return self.request_session


class Token:
    """
    Class to encapsulate the details of the authentication token.
    """

    def __init__(self, type, access):
        """
        Initializes the token with type and value.

        :param type: Token type (e.g., "Bearer").
        :param access: Token value.
        """
        self.tokenType = type
        self.accessToken = access

    def __str__(self):
        """
        Returns the token as a string.
        """
        return f'{self.tokenType} {self.accessToken}'