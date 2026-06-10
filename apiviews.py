"""
This module contains API views to support viewing and interacting with a
sheetapp

"""

import logging
import fnmatch
import time
import json
import csv
import uuid

from django.urls import reverse
import django.core.exceptions

from django.conf import settings

from django.utils.decorators import method_decorator
from django.views.decorators.csrf import csrf_exempt

from django.core.mail import EmailMultiAlternatives
from django.core.validators import validate_email
from django.core.exceptions import ValidationError
from email.utils import parseaddr

from rest_framework import exceptions
from rest_framework.response import Response
from rest_framework.views import APIView
import rest_framework.parsers
import rest_framework.authentication

from .jwt_helper import authenticate_optional_jwt, verify_jwt
from .context import get_app_context
from . import models
from .exceptions import DisallowedAction
from .utils import remove_formula_from_noneditable
from . import backend
from . import instancehtml
from . import inject
from . import rangeutil

logger = logging.getLogger("sheets2web.api")

class _APIMixin:
    """This class should be mixed in to all DRF views"""
    authentication_classes = [
        # Defer user authentication to Django. Users will be logged in using
        # django's authentication framework, even if identified via oauth,
        # so this is necessary so that we can check ACLs
        rest_framework.authentication.SessionAuthentication,
    ]
    parser_classes = [rest_framework.parsers.JSONParser]
    def initial(self, request, *args, **kwargs):
        """Runs unconditionally right before the handler

        May raise an APIException
        """
        super().initial(request, *args, **kwargs)

        # Requiring all requests to have this content type also forces browsers
        # to do a cors preflight request, as simple cors requests will be
        # rejected. This is necessary to enforce the origin checks that the
        # api does.
        # (check only POST requests--OPTIONS requests don't have a content
        # type but should still succeed)
        if request.method == "POST" and request.content_type != "application/json":
            raise exceptions.UnsupportedMediaType(request.content_type)

        appuuid = kwargs['appuuid']
        try:
            app = models.SheetApplet.objects.get(uuid=appuuid)
        except (models.SheetApplet.DoesNotExist,
                django.core.exceptions.ValidationError):
            # A ValidationError error may be raised if a malformed uuid is given
            raise exceptions.NotFound()
        self.app = app

    def finalize_response(self, request, response, *args, **kwargs):
        response = super().finalize_response(request, response, *args, **kwargs)

        # CORS support
        # We have to check if deployment exists on the view. The above
        # initial() call may error before it gets set.

        def origin_allowed(origin, allowed):
            """ Allow glob-style wildcard patterns in allowed list
            """
            for pattern in allowed:
                if fnmatch.fnmatch(origin, pattern):
                    return True
            return False

        if hasattr(self, "app") and self.app.cors:
            origin = request.headers.get("origin", None)
            allowed = self.app.allowed_origin_list
            if origin is not None:
                # Cors request
                #if origin in allowed:
                if origin_allowed(origin, allowed):
                    response['Access-Control-Allow-Origin'] = origin
                    response['Access-Control-Allow-Methods'] = ', '.join(self.allowed_methods)
                    response['Access-Control-Allow-Headers'] = 'Content-Type, X-CSRFToken'
        return response

    def handle_exception(self, e):
        """Override handle_exception() to handle exceptions from the requests
        library.

        This only applies to rest framework views.
        """
        if isinstance(e, backend.UserError):
            logger.error("Error connection to backend: " + str(e))

            response = Response({"detail": str(e)},
                            status=500 if isinstance(e, backend.ServerError) else 400)
            response.exception = True
            return response
        else:
            return super().handle_exception(e)

# Remember that docstrings of APIViews are public information. rest_framework
# uses them by default in OPTIONS responses and the browse-able api

@method_decorator(csrf_exempt, name='dispatch')  # Exempt ONLY the JWT POST
class APIinit(_APIMixin, APIView):
    """Initialize a session. This must be called before interacting with an
    App instance.

    Request parameters: None (although the request must still be a POST
    request with content type "application/json")

    Response parameters:

    * session: the session UUID to pass to each interact API call
    * token: the UUID to pass to each incrementCounter API call in strict mode voting
    * app: The UUID of the app that was requested
    * name: The name of the app
    * interacturl: the url to use to interact with this session
    * values: A list of (sheetname, cellinfo) tuples indicating the latest
        values for this instance. Cellinfo is a dict of info about the cell
        (see below)
    * revision: An integer indicating the revision ID. This is used when
        making changes so the server can keep track of which new values to send
        back
    * views: A list of view objects, see below.

    Cellinfo objects have the following fields:

    * addr: the cell address string
    * data: if the type is numeric, this is the number. Otherwise this is
        the same as the text field. This is useful for integrating with
        charting libraries
    * datatype: "numeric", "string", "error", or "n/a"
    * text: the formatted text representation of the cell contents. This
        should be displayed to the user
    * formula: formula of this cell, only sent for editable cells. This
        is the value the user should edit, and after editing should be sent
        back to the server

    View objects have the following fields:

    * name: the name of the view
    * sheetName: The name of the sheet
    * range: The cell range of this view
    * isInvisible: Boolean indicating this view should not be shown to users
    * html: A string of HTML representing a table for this view. Only set if
      the view is not invisible
    * editable: A list of {range: rangestr} objects, where rangestr is a
      string representing a range of cells that are user-editable
    """
    def get_view_name(self):
        # used for OPTIONS requests
        return "API Init"

    def post(self, request, *args, **kwargs):
        
        context = get_app_context(request, self.app)
        app = self.app

        user = request.user if request.user.is_authenticated else None
        # Check for JWT if this is an SSO app and not in preview mode
        if 'mode' in app.tags and app.tags['mode'] == 'sso' and not context['preview']:
            # Check for SSO authentication in request.data['auth']
            if 'auth' in request.data:
                jwt_auth = request.data['auth']
                try:
                    authenticate_optional_jwt(request, 'use_apps',
                                            expected_app_uuid=kwargs['appuuid'],
                                            jwt_auth=jwt_auth,
                                            redeem_jti=True
                                            )
                except Exception as e:
                    logger.warning("Init: JWT authentication failed: {}".format(e))
                    return Response({"detail": str(e)}, status=403)
                user = request.user

        try:
            # Preview forces it into memoryless mode and returns an instance
            # from the staging version of the app. It will raise
            # DisallowedError if the user isn't the owner.
            instance = self.app.initialize_instance(
                request.user,
                context,
            )
        except DisallowedAction as e:
            return Response({"detail": str(e)}, status=403)

        # This app may be different than self.app we requested!
        app = instance.app

        # Get the latest revision for this instance
        inputhistory = instance.get_input_history()


        # Get the windows this user has access to, both readable and writable
        # windows
        deployment_mode = app.get_deployment_mode()
        if not context['preview'] and deployment_mode in ['restricted', 'collaborative']:
            access_code = request.data['access_code'] if 'access_code' in request.data else None
            # Save the access code in the session, associated with this session key
            session_key = request.data.get('session_key')
            if access_code is not None and access_code != '':
                if session_key is None:
                    session_key = str(uuid.uuid4()) # create a new session key
                request.session[session_key] = access_code
            else:
                access_code = request.session.get(session_key, '')
        else:
            access_code = None
            session_key = None

        read_windows, write_windows = app.get_window_access(user, context, access_code)

        # Get injected cell contents
        injected = inject.get_injected_cells(
            request,
            app,
            context,
        )

        # Get the latest version of all cells in the windows the user has
        # access to.
        # output format is a list of (sheetname, cellinfo)
        outputs = inputhistory.get_cells(
            windows=[(x.sheetname, x.range, x.invisible) for x in read_windows],
            injected=injected,
        )

        # Get the set of all editable cells for this user
        # This will be a set of (sheetname, celladdr) tuples
        all_editable_cells = set()
        for window in write_windows:
            all_editable_cells.update(window.get_editable_cells())

        remove_formula_from_noneditable(outputs, all_editable_cells)

        # Gives a list of HTML strings, one per window in the windows list
        window_html = instancehtml.get_window_html(
            app,
            read_windows,
            write_windows,
        )


        # make a list of named ranges within each view
        namedictlist = []
        if app.namedranges:
            for view in read_windows:
                namedict = {}
                for name, range in app.namedranges.items():
                    sheet, rng = range.split("!")
                    if sheet != view.sheetname:
                        continue
                    if not rangeutil.is_sub_range(rng, view.range):
                        continue
                    # at this point we have a named range within the view
                    # add it to the dictionary
                    namedict[name.lower()] = rng
                namedictlist.append(namedict)
        else:
            for view in read_windows:
                namedictlist.append({})

        # Make a copy of app.tags without private tags
        # so that they are not exposed to the client.
        # Note that passwordList is a legacy private tag
        # which is why it's removed separately.
        client_tags = dict(app.tags)
        if "private" in client_tags:
            del client_tags["private"]
        if "passwordList" in client_tags:
            del client_tags["passwordList"]

        data = {
            "session": str(instance.uuid),
            "session_key": session_key, # token for retrieving access_code from session storage
            "name": app.name,
            "token": str(uuid.uuid4()), # unique token (useful when "session" is not unique)

            # Give the original app ID to the client. They will still use the
            # original URL of the production app, for backwards
            # compatibility, even if we're interacting with the staging app
            "app": str(self.app.uuid),
            "interacturl": request.build_absolute_uri(reverse(
                "api_interact",
                kwargs={"appuuid": str(self.app.uuid)}
            )),

            "values": outputs,
            "revision": inputhistory.id,
            "tags": client_tags,
            "views": [
                {
                    "name": view.name,
                    "sheetName": view.sheetname,
                    "range": view.range,
                    "nameList": namedict,
                    "isInvisible": view.invisible,
                    "html": viewhtml,
                    "editable": [
                        {'range': x}
                        for x in view.editable_cellrange_list()
                    ] if view in write_windows else [],
                }
                for view, viewhtml, namedict in zip(read_windows, window_html, namedictlist)
            ],
        }

        return Response(data, status=200)
api_init = APIinit.as_view()


class APIInteract(_APIMixin, APIView):
    """Interact with an app

    Request parameters:

    * session: The session ID given from the initialize API call
    * revision: the revision id that was last sent to the client
    * inputs: new cell values. This should be a list of (sheetname,
        celladdr, value)

    Response parameters:

    * revision: the new revision. May be the same as the old revision,
        if nothing changed. This may be different even if no inputs were
        given (if another client made a change)
    * values: new cell values that have changed between the given revision
        and the new one. This is a list of (sheetname, cellinfo)
        and includes cells that were in the inputs list, as well as any
        other cells that have changed between the given revision and the
        new revision.

    To issue a keepalive for the session so it doesn't time out, pass an
    empty list for the "inputs" parameter and pass the same revision.

    Calling this API with an empty "inputs" list is also useful to request
    any changes that were made by other clients since the given revision.
    """
    def post(self, request, *args, **kwargs):
        # Note about security: there are no ACL checks performed by this
        # view. If you know an instance's UUID, you can interact with it. I
        # believe this is still secure for two reasons:
        # 1. The only way to get an instance UUID is to call the api_init
        #    view, which performs access checks.
        # 2. Instance UUIDs are generated randomly and with enough entropy to
        #    be unguessable
        # 3. The instance UUID only stays in memory in the client's browser
        #    as a javascript variable. This is about as secure and about as
        #    likely to leak as the Django session cookie, which is also
        #    unguessable, stored in the browser, sent with every request,
        #    and allows access to sheets if leaked.
        #
        # So the only way to steal an instance you didn't initialize is to
        # MITM a connection (and defeat HTTPS), or find a XSS flaw and
        # execute some malicious javascript to steal the instance UUID.
        #
        # Session cookies are protected from XSS by the HTTPOnly flag which
        # tells the browser to make the cookie inaccessible from javascript.
        #
        # I originally had code to save instance uuids in a session variable,
        # which would eliminate any XSS vulnerabilities, but the downside is
        # that it uses an unbounded amount of server storage for the list
        # of authorized instances, and the check has to do an O(n) contains
        # operation. Perhaps a theoretical problem, it still exists. Since
        # the benefits were so small (XSS is unlikely with django's
        # templating engine and default settings), I took the code out.
        #
        # If such a check turns out to be important, here's an idea:
        # Store the session key of the user's session on the instance model.
        # This check would have to be turned off for third party origins
        # interacting via CORS requests though.

        try:
            instanceid = request.data['session']
        except KeyError:
            return Response({"detail": "key \"session\" required"},
                            status=400)

        # We have an app and an instance ID. The Instance.get_instance()
        # classmethod will return the instance we should actually interact
        # with, which may or may not be an instance for the same app we
        # requested due to the staging/production feature
        try:
            instance = models.Instance.get_instance(
                instanceid,
                self.app,
            )
        except models.Instance.DoesNotExist:
            raise exceptions.NotFound()

        app = instance.app # May not be the same!

        try:
            current_revision_id = request.data['revision']
        except KeyError:
            return Response({"detail": "key \"revision\" required"},
                            status=400)
        if not isinstance(current_revision_id, int):
            return Response({"detail": "revision must be an integer"},
                            status=400)
        try:
            current_revision = instance.inputhistory_set.get(
                id=current_revision_id
            )
        except models.InputHistory.DoesNotExist:
            return Response({"detail": "Unknown revision id"},
                            status=400)

        try:
            new_inputs = request.data['inputs']
        except KeyError:
            return Response({"detail": "key inputs required"},
                            status=400)
        if not isinstance(new_inputs, list):
            return Response({"detail": "inputs must be a list"},
                            status=400)

        try:
            force_inject = request.data['force_inject']
        except KeyError:
            force_inject = False
        if not isinstance(force_inject, bool):
            force_inject = False

        context = get_app_context(request, app)

        # Get the windows this user has write access to
        user = request.user if request.user.is_authenticated else None
        deployment_mode = app.get_deployment_mode()
        if deployment_mode in ['restricted', 'collaborative']:
            # Retrieve session token and access code
            session_key = request.data.get('session_key')
            access_code = None
            if session_key:
                access_code = request.session.get(session_key, None)
        else:
            access_code = ''
        read_windows, write_windows = app.get_window_access(user, context, access_code)

        # This is a set of (sheetname, celladdr) for each editable cell.
        editable = set()
        for w in write_windows:
            editable.update(w.get_editable_cells())

        # Check that all input cells are within an editable range
        for new_input in new_inputs:
            try:
                editsheet, editcell, value = new_input
            except (ValueError, TypeError):
                # ValueError - wrong number of arguments to unpack
                # TypeError - passed in a non-list and can't unpack
                return Response({"detail": "inputs must be a list of "
                                            "[sheetname, celladdr, value]"},
                                status=400)
            if (editsheet, editcell) not in editable:
                return Response({"detail": "You may not edit cell {} "
                                            "on sheet {}".format(
                    editcell, editsheet
                )},
                status=400)

        # Attach this user to the new revision if they're logged in. For
        # deployments that are behind an access list, authorization should
        # have already been checked, but other deployments don't require
        # logging in so this may be the anonymous user here.
        user = request.user if request.user.is_authenticated else None

        new_revision = instance.change(new_inputs, user, context)

        # Optimization for keepalive path: current revision is the same as
        # new revision
        if (new_revision == current_revision and not force_inject):
            return Response({
                "revision": new_revision.id,
                "values": [],
            }, status=200)

        # Get injected cell contents
        injected = inject.get_injected_cells(request, app, context)

        cell_changes = new_revision.calculate_outputs(
            since=current_revision,
            windows=[(x.sheetname, x.range, x.invisible)
                     for x in read_windows],
            injected=injected,
        )

        remove_formula_from_noneditable(cell_changes, editable)

        return Response({
            "revision": new_revision.id,
            "values": cell_changes,
            "push_updated": new_inputs != [],
        }, status=200)

api_interact = APIInteract.as_view()

class APISubmit(_APIMixin, APIView):
    """Submit the current app state

    If submissions are enabled on this deployment, this API call submits the
    current sheet state. What happens with submissions depends on the
    deployment settings.

    Request parameters:
    * session: The session ID given from the initialize API call

    Note: The most recent revision is saved, which may or may not be the
    revision currently being shown by the user-agent.

    Returns status 204 No Content on success

    If this API is called on a deployment that has submissions disabled,
    a 400 error code is returned.

    If the session key is not given or is invalid, a 400 error code is returned.

    """
    def post(self, request, *args, **kwargs):

        # Check if submissions are enabled. Currently this check just looks
        # for the existence of a specially named window. Performs a single
        # database query that matches on the window name.
        if not self.app.window_set.filter(
            name="-- Submit Enable --"
        ).exists() and "submitButton" not in self.app.tags:
            return Response({"detail": "Submissions are not enabled for this "
                                       "deployment"}, status=400)

        try:
            instanceid = request.data['session']
        except KeyError:
            return Response({"detail": "key \"session\" required"},
                            status=400)

        try:
            instance = models.Instance.get_instance(
                instanceid,
                self.app
            )
        except models.Instance.DoesNotExist:
            raise exceptions.NotFound()

        app = instance.app

        # Get latest revision
        inputs = instance.get_input_history()

        # Get current user
        user = request.user if request.user.is_authenticated else None

        # Get injected cell contents, and save that along with the inputs for
        # this snapshot
        injected = inject.get_injected_cells(request, app)
        input_cells = injected + inputs.inputs

        snapshot = models.Snapshot()
        snapshot.app = app
        snapshot.inputs = input_cells
        snapshot.user = user
        # Any other useful info we want to save can go here
        snapshot.userinfo = {
            "ip": get_client_ip(request),
            "origin": request.headers.get("origin"),
            "useragent": request.headers.get("user-agent"),
            "referer": request.headers.get("referer"),
        }
        snapshot.save()
        return Response(status=204)
api_submit = APISubmit.as_view()


#
# Utility to validate email addresses
#
def validateEmail( email ):
    try:
        # ignore the display name
        validate_email(parseaddr(email)[1])
        return True
    except ValidationError:
        return False

# utility for validating email address list
def validateEmailList( email_list ):
    # validate email addresses, using csv to parse addresses
    reader = csv.reader(email_list)
    for row in reader:
        addresses = row
        for addr in addresses:
            if not validateEmail(addr):
                return False
    return True

# utility for finding invalid email addresses in a comma-separated list
def findInvalidEmailAddresses( email_list ):
    invalid_emails = []
    # validate email addresses, using csv to parse addresses
    reader = csv.reader(email_list)
    for row in reader:
        addresses = row
        for addr in addresses:
            if not validateEmail(addr):
                invalid_emails.append(addr)
    return invalid_emails


#
# Utility to get client IP
#
def get_client_ip(request):
    x_forwarded_for = request.headers.get('x-forwarded-for')
    if x_forwarded_for:
        ip = x_forwarded_for.split(',')[0]
    else:
        ip = request.META.get('REMOTE_ADDR')
    return ip


class APISubmitMail(_APIMixin, APIView):
    """Send an email to the specified list or the app owner with the submitted data

    Request parameters:
    * plain_text - the table to be included in the email as plain text
    * html - an html table to be included in the email
    * csv - a csv representation of the table
    Optional parameters:
    * subject - email subject
    * cc - email cc list

    Returns status 204 No Content on success
    """
    def post(self, request, *args, **kwargs):

        try:
            plain_text = request.data['plain_text']
        except KeyError:
            return Response({"detail": "key \"plain_text\" required"},
                            status=404)

        try:
            html = request.data['html']
        except KeyError:
            return Response({"detail": "key \"html\" required"},
                            status=404)

        try:
            csvdata = request.data['csv']
        except KeyError:
            return Response({"detail": "key \"csv\" required"},
                            status=404)

        try:
            tags = dict(self.app.tags)
            private_tags = json.loads(tags["private"])
            submitEmail = private_tags["submitEmail"]
        except:
            submitEmail = [str(self.app.owner.users.all()[0])]

        # get optional parameters
        if "cc" in request.data:
            cc = request.data['cc']
        else:
            cc = None

        if "subject" in request.data:
            subject = request.data['subject']
        else:
            subject = '[NExS Submit] ' + str(self.app.name)

        # validate cc addresses if applicable
        if cc is not None:
            invalid_emails = findInvalidEmailAddresses([cc])
            num_invalid = len(invalid_emails)
            if num_invalid > 0:
                if num_invalid == 1:
                    err_msg = f'{invalid_emails[0]} is not a valid email address'
                else:
                    err_msg = f'{", ".join(invalid_emails)} are not valid email addresses'
                return Response({"detail": err_msg}, status=404)

        # create email
        email = EmailMultiAlternatives(
            subject,
            plain_text,				# plain text content
            '"NExS" <no-reply@app.nexs.com>',
            submitEmail
        )
        email.attach_alternative(html, "text/html")
        # attach the CSV file
        email.attach('data.csv', csvdata, "text/csv")
        if cc != None:
            reader = csv.reader([cc])
            email.cc = [];
            for row in reader:
                for addr in row:
                    email.cc.append(addr.strip())
        
        count = len(submitEmail) + len(email.cc)
        if not settings.DEBUG:
            app_id = self.app.uuid.urn.split(":")[-1]
            logger.info(f'API submit_mail: source={app_id}, count={count}')
            try:
                email.send()
            except:
                logger.warning('API submit_mail failed!')
                return Response({"detail": "A submission error occurred, please try again later."}, status=404)
        else:
            logger.debug(f'submit_mail: to={submitEmail}, cc="{cc}", subject="{subject}"')


        return Response(status=204)

api_submit_mail = APISubmitMail.as_view()


class APISendMail(_APIMixin, APIView):
    """Send an email to a list of addresses. The "from" address will be "message-service@app.nexs.com".
       The "reply-to" address will be the "submitEmail" tag or the app owner's name and email address.

    Request parameters:
    * plain_text - the table to be included in the email as plain text
    * html - an html table to be included in the email
    * send_to - a comma-separated list of email addresses for the "To:" line
    * cc (optional) - a comma-separated list of email addresses for the "Cc:" line
    * bcc (optional) - a comma-separated list of email addresses for the "Bcc:" line

    Returns status 204 No Content on success
    """
    def post(self, request, *args, **kwargs):

        # TODO: check to make sure user is authenticated (request.user.is_authenticated) or that request.data['access_code'] is valid
        """
        if not request.user.is_authenticated:
            # check access code protected app
            # TODO: may want to put this in it's own app method...
            tags = dict(self.app.tags)
            #if tags['mode'] == 'open':
            if self.app.get_deployment_mode() == 'open':    # backwards compatibility
                return Response({"detail": "email sending from open access apps not allowed"},
                                status=405)
            # at this point we should have an access code app ("restricted" or "collaborative")
            # check request.data for a view and access_code
            windows = self.app.window_set.all()
            access_code = request.data['access_code']
            view = request.data['view']
            viewNum = None
            for i in range(len(windows)):
                if windows[i].name == view:
                    viewNum = i
                    break
            if viewNum == None:
                return Response({"detail": "email sending authorization failed"},
                                status=405)
            passwordKeys = set(json.loads(tags['passwordKeyList'])[viewNum].split(','))
            passwordList = json.loads(tags['passwordList'])
            authenticated = False
            for key in passwordKeys:
                if key in passwordList and passwordList[key] == access_code:
                    authenticated = True
                    break
            if not authenticated:
                return Response({"detail": "email sending authorization failed"},
                                status=405)
            # at this point access code (access_code) authentication has succeeded.
            """

        owner = self.app.owner.users.get()   # get the first user from users

        address_list = []
        try:
            send_to = request.data['send_to']
            address_list.append(send_to)
        except KeyError:
            return Response({"detail": "\"to\" required"},
                            status=404)

        try:
            subject = request.data['subject']
        except KeyError:
            return Response({"detail": "\"subject\" required"},
                            status=404)

        try:
            plain_text = request.data['plain_text']
        except KeyError:
            return Response({"detail": "\"message\" required"},
                            status=404)

        try:
            html = request.data['html']
        except KeyError:
            return Response({"detail": "\"message\" required"},
                            status=404)

        # get optional parameters
        if "cc" in request.data:
            cc = request.data['cc']
            address_list.append(cc)

        if "bcc" in request.data:
            bcc = request.data['bcc']
            address_list.append(bcc)

        # validate email addresses, using csv to parse addresses
        reader = csv.reader(address_list)
        for row in reader:
            addresses = row
            for addr in addresses:
                if not validateEmail(addr):
                    return Response({"detail": addr+" is not a valid email address"},
                                status=404)
        
        # validate email addresses
        invalid_emails = findInvalidEmailAddresses(address_list)
        num_invalid = len(invalid_emails)
        if num_invalid > 0:
            if num_invalid == 1:
                err_msg = f'{invalid_emails[0]} is not a valid email address'
            else:
                err_msg = f'{", ".join(invalid_emails)} are not valid email addresses'
            return Response({"detail": err_msg}, status=404)

        try: # if specified, use the submitEmail tag as the reply-to
            tags = dict(self.app.tags)
            private_tags = json.loads(tags["private"])
            reply_to = private_tags["submitEmail"]
            from_address = parseaddr(reply_to[0])
            display_name = from_address[0]
            if display_name == '':
                display_name = from_address[1]
        except: # fall back to app ownser's email
            display_name = " ".join([owner.first_name, owner.last_name]).strip()
            if display_name == '':
                display_name = owner.email
            reply_to = ['"' + display_name + '" <' + owner.email + '>']

        reader = csv.reader([send_to])
        to_addresses = []
        for row in reader:
            for addr in row:
                to_addresses.append(addr.strip())

        app_id = self.app.uuid.urn.split(":")[-1]
        email = EmailMultiAlternatives(
            subject,
            plain_text,				# plain text content
            '"' + display_name + '" <messaging-service@app.nexs.com>',
            to_addresses,
            headers={'X-NX-Origin': app_id}
        )
        email.attach_alternative(html, "text/html")
        email.reply_to = reply_to
        if 'cc' in locals():
            reader = csv.reader([cc])
            email.cc = [];
            for row in reader:
                for addr in row:
                    email.cc.append(addr.strip())
        if 'bcc' in locals():
            email.bcc = [];
            reader = csv.reader([bcc])
            for row in reader:
                for addr in row:
                    email.bcc.append(addr.strip())
        count = len(to_addresses) + len(email.cc) + len(email.bcc)

        if not settings.DEBUG:
            logger.info(f'API send_mail: source={app_id}, count={count}')
            try:
                email.send()
            except:
                logger.warning('API send_mail failed!')
                return Response({"detail": "A sending error occurred, please try again later."}, status=404)
        else:
            logger.debug(f'send_mail: to={to_addresses} reply-to={email.reply_to} display_name={display_name}')
            logger.debug(email)

        return Response(status=204)

api_send_mail = APISendMail.as_view()

#
# utility function to get the updates resulting from updates of shared cells (locks, counters)
#
def get_shared_cell_updates(self, request):
    # The cell lock was successful.  Now get the resulting changes
    instanceid = request.data['session']
    try:
        instance = models.Instance.get_instance(
            instanceid,
            self.app,
        )
    except models.Instance.DoesNotExist:
        raise exceptions.NotFound()

    app = instance.app # May not be the same!

    try:
        last_revision = instance.inputhistory_set.order_by("id").last()
    except models.InputHistory.DoesNotExist:
        return Response({"detail": "Unknown revision"},
                        status=400)

    context = get_app_context(request, app)

    # Get the windows this user has write access to
    user = request.user if request.user.is_authenticated else None
    access_code = request.data['access_code'] if 'access_code' in request.data else ''
    read_windows, write_windows = app.get_window_access(user, context, access_code)

    # Get injected cell contents
    injected = inject.get_injected_cells(request, app, context)

    cell_changes = last_revision.calculate_outputs(
        since=last_revision,
        windows=[(x.sheetname, x.range, x.invisible)
                 for x in read_windows],
        injected=injected,
    )

    editable = set()
    for w in write_windows:
        editable.update(w.get_editable_cells())
    remove_formula_from_noneditable(cell_changes, editable)

    return Response({
        "success": True,
        "values": cell_changes,
    }, status=200)

class APIGetCellLock(_APIMixin, APIView):
    """Attempt to get a temporary cell lock

    The cell lock fails if the cell is already locked by another
    session. If successful, the lock will expire if not confirmed
    in 5 minutes.

    Request parameters:
    * session: The session ID given from the initialize API call
    * sheet: The sheet name of the cell lock
    * cell: The cell address of the cell lock

    Returns status 200 {success: TrueOrFalse}
    """
    def post(self, request, *args, **kwargs):

        try:
            session = request.data['session']
        except KeyError:
            return Response({"detail": "key \"session\" required"},
                            status=400)

        try:
            sheet = request.data['sheet']
        except KeyError:
            return Response({"detail": "key \"sheet\" required"},
                            status=400)

        try:
            cell = request.data['cell']
        except KeyError:
            return Response({"detail": "key \"cell\" required"},
                            status=400)

        success = self.app.get_cell_lock(sheet, cell, session)

        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_get_cell_lock = APIGetCellLock.as_view()

class APIConfirmCellLock(_APIMixin, APIView):
    """Attempt to make a cell lock permanent

    The cell must already have a temporary lock owned by the session.
    The confirm lock fails if the cell is already locked by another
    session. If successful, the temporary lock will be made permanent
    and owned by the session.

    Request parameters:
    * session: The session ID given from the initialize API call
    * sheet: The sheet name of the cell lock
    * cell: The cell address of the cell lock
    * expires (defalt=None): The lock's expiration date as ISO 8601

    Returns status 200 {success: TrueOrFalse}
    """
    def post(self, request, *args, **kwargs):

        try:
            session = request.data['session']
        except KeyError:
            return Response({"detail": "key \"session\" required"},
                            status=400)

        try:
            sheet = request.data['sheet']
        except KeyError:
            return Response({"detail": "key \"sheet\" required"},
                            status=400)

        try:
            cell = request.data['cell']
        except KeyError:
            return Response({"detail": "key \"cell\" required"},
                            status=400)

        try:
            expires = request.data['expires']
        except:
            expires = None

        if expires != None:
            try:
                expires = time.mktime(time.strptime(expires, "%Y-%m-%d"))
            except KeyError:
                return Response({"detail": "key \"expires\" parse error"},
                                status=400)

        user = request.user if request.user.is_authenticated else None

        success = self.app.confirm_cell_lock(user, sheet, cell, session, expires)
        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_confirm_cell_lock = APIConfirmCellLock.as_view()

class APIReleaseCellLock(_APIMixin, APIView):
    """Attempt to release a cell lock

    A cell lock can only be released if the session parameter
    matches the session ID associated with the lock. Applies to
    both temporary and permanent locks.

    Request parameters:
    * session: The session ID given from the initialize API call
    * sheet: The sheet name of the cell lock
    * cell: The cell address of the cell lock

    Returns status 200 {success: TrueOrFalse}
    """
    def post(self, request, *args, **kwargs):

        try:
            session = request.data['session']
        except KeyError:
            return Response({"detail": "key \"session\" required"},
                            status=400)

        try:
            sheet = request.data['sheet']
        except KeyError:
            return Response({"detail": "key \"sheet\" required"},
                            status=400)

        try:
            cell = request.data['cell']
        except KeyError:
            return Response({"detail": "key \"cell\" required"},
                            status=400)

        user = request.user if request.user.is_authenticated else None
        success = self.app.release_cell_lock(user, sheet, cell, session)

        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_release_cell_lock = APIReleaseCellLock.as_view()

class APIReleaseAllCellLocks(_APIMixin, APIView):
    """Release all cell locks, only if the user is the ap owner

    A cell lock can only be released if the session parameter
    matches the session ID associated with the lock. Applies to
    both temporary and permanent locks.

    Request parameters:
    * session: The session ID given from the initialize API call
    * sheet: The sheet name of the cell lock
    * cell: The cell address of the cell lock

    Returns status 200 {success: TrueOrFalse}
    """
    def post(self, request, *args, **kwargs):

        user = request.user if request.user.is_authenticated else None
        success = self.app.release_all_cell_locks(user)

        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_release_all_cell_locks = APIReleaseAllCellLocks.as_view()

# Counter Group API

class APIIncrementCounter(_APIMixin, APIView):
    """Attempt to increment a counter

    Attempt to increment a cell counter. The counter must be in the
    enabled state, and if the counter mode is "strict" the session ID
    is checked to make sure a vote has not already been registered.

    Request parameters:
    * group: the name of the counter group being operated on
    * index: the index within the group's cellRange (row-major order)
    * session: The session ID given from the initialize API call
    * token: The session token given from the initialize API call

    Returns status 200 {success: TrueOrFalse, values: cell_changes}
    """
    def post(self, request, *args, **kwargs):

        try:
            client_ip = get_client_ip(request)
            token = request.data['token']
        except KeyError:
            return Response({"detail": "key \"token\" required"},
                            status=400)

        try:
            group = request.data['group']
        except KeyError:
            return Response({"detail": "key \"group\" required"},
                            status=400)

        try:
            index = request.data['index']
        except KeyError:
            return Response({"detail": "key \"index\" required"},
                            status=400)

        success = self.app.increment_counter(group, index, token)
        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_increment_counter = APIIncrementCounter.as_view()

class APIResetCounter(_APIMixin, APIView):
    """Attempt to reset a counter

    Attempt to reset a cell counter group. If successful, all values
    within the counter are reset to zero, and the sidList will be set
    to an empty list. The "enabled" property is not affected.

    Request parameters:
    * group: the name of the counter group being operated on

    Returns status 200 {success: TrueOrFalse, values: cell_changes}
    """
    def post(self, request, *args, **kwargs):

        try:
            group = request.data['group']
        except KeyError:
            return Response({"detail": "key \"group\" required"},
                            status=400)

        success = self.app.reset_counter(group)
        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_reset_counter = APIResetCounter.as_view()

class APISetCounterState(_APIMixin, APIView):
    """Attempt to enable or disable a counter

    Attempt to reset a cell counter group. If successful, all values
    within the counter are reset to zero, and the sidList will be set
    to an empty list. The "enabled" property is not affected.

    Request parameters:
    * group: the name of the counter group being operated on
    * enabled: True or False

    Returns status 200 {success: TrueOrFalse, values: cell_changes}
    """
    def post(self, request, *args, **kwargs):

        try:
            group = request.data['group']
        except KeyError:
            return Response({"detail": "key \"group\" required"},
                            status=400)

        try:
            state = request.data['state']
            state_options = {"enabled": True, "disabled": False}
            enabled = state_options[state]
            logger.debug("api_set_counter_state: enabled = {}".format(enabled))
        except KeyError:
            return Response({"detail": "key \"state\" missing or invalid"},
                            status=400)

        success = self.app.enable_counter(group, enabled)
        if success == False:
            return Response({"success": success}, status=200)

        return get_shared_cell_updates(self, request)

api_set_counter_state = APISetCounterState.as_view()

class APIsetAspectRatio(_APIMixin, APIView):
    def post(self, request, *args, **kwargs):
        app = self.app
        if hasattr(app, 'staging'):
            app = app.get_staging_app()
        tags = app.tags
        tags['aspectRatio'] = request.data['aspectRatio']
        app.save()
        return Response({"success": True, "updated": True}, status=200)
api_set_aspect_ratio = APIsetAspectRatio.as_view()