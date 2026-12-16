/**
 *  Microsoft Graph Mail Notification Driver
 *
 *  Sends Hubitat notifications through Microsoft Graph sendMail using the
 *  OAuth2 client-credentials flow. No SMTP connection and no STARTTLS.
 *
 *  NOT TESTED ON A REAL HUB. Syntax was compile-checked offline against
 *  stubbed Hubitat APIs only. See README.md in this folder.
 *
 *  Version 1.0.0
 */

metadata {
    definition(
        name: "Microsoft Graph Mail Notification",
        namespace: "community",
        author: "Hubitat community driver",
        singleThreaded: true
    ) {
        capability "Notification"
        capability "Actuator"

        command "sendEmail", [
            [name: "to*", type: "STRING", description: "Recipient, or several separated by commas or semicolons"],
            [name: "subject*", type: "STRING", description: "Email subject"],
            [name: "body*", type: "STRING", description: "Plain-text body"]
        ]
        command "sendHtmlEmail", [
            [name: "to*", type: "STRING", description: "Recipient, or several separated by commas or semicolons"],
            [name: "subject*", type: "STRING", description: "Email subject"],
            [name: "htmlBody*", type: "STRING", description: "HTML body"]
        ]
        command "refreshToken", [[name: "info", type: "STRING", description: "No input needed. Requests a new Graph access token."]]
        command "clearToken"
        command "sendTestEmail"

        attribute "status", "string"
        attribute "lastError", "string"
        attribute "lastSent", "string"
        attribute "lastRecipient", "string"
        attribute "lastSubject", "string"
        attribute "lastHttpStatus", "string"
        attribute "tokenStatus", "string"
        attribute "tokenExpires", "string"
    }

    preferences {
        section("Microsoft Entra app (client credentials)") {
            input name: "tenantId", type: "text", title: "Directory (tenant) ID", required: true
            input name: "clientId", type: "text", title: "Application (client) ID", required: true
            input name: "clientSecret", type: "password", title: "Client secret value", required: true
            input name: "mailbox", type: "text", title: "Sending mailbox (user principal name or object id)", description: "Graph sends as this mailbox. It must be the mailbox the app is scoped to.", required: true
        }
        section("Message defaults") {
            input name: "fromAddress", type: "text", title: "From address (optional)", description: "Leave blank to send as the mailbox above. A different address requires Send As on that mailbox, or Graph returns an error after accepting the request only when Exchange rejects the send.", required: false
            input name: "fromName", type: "text", title: "From display name (optional)", required: false
            input name: "defaultRecipient", type: "text", title: "Default recipient(s)", description: "Used by deviceNotification. Separate multiple addresses with commas.", required: true
            input name: "defaultSubject", type: "text", title: "Default subject for deviceNotification", defaultValue: "Hubitat notification", required: false
            input name: "notificationFormat", type: "enum", title: "deviceNotification body format", options: ["text", "html"], defaultValue: "text", required: false
            input name: "saveToSentItems", type: "bool", title: "Save a copy to the mailbox Sent Items folder", defaultValue: false, required: false
        }
        section("HTTP and token") {
            input name: "httpTimeout", type: "number", title: "HTTP timeout (seconds)", defaultValue: 20, range: "5..60", required: false
            input name: "tokenRefreshSkew", type: "number", title: "Refresh the token this many seconds before it expires", defaultValue: 300, range: "30..1800", required: false
        }
        section("Logging") {
            input name: "logEnable", type: "bool", title: "Enable debug logging", defaultValue: true, required: false
            input name: "txtEnable", type: "bool", title: "Enable description (info) logging", defaultValue: true, required: false
        }
    }
}

def installed() {
    logDebug "installed()"
    initialize()
}

def updated() {
    logDebug "updated()"
    unschedule()
    clearTokenState("settings changed")
    initialize()
}

def initialize() {
    logDebug "initialize()"
    if (logEnable) {
        runIn(1800, "logsOff")
    }
    if (!settingsAreComplete()) {
        setStatus("not configured", "Fill in tenant ID, client ID, client secret, sending mailbox, and default recipient.")
        sendEvent(name: "tokenStatus", value: "none")
        return
    }
    setStatus("ready", null)
    if (!state.tokenStatus) {
        sendEvent(name: "tokenStatus", value: "none")
    }
}

def logsOff() {
    log.warn "Debug logging disabled after 30 minutes"
    device.updateSetting("logEnable", [value: "false", type: "bool"])
}

/**
 * Notification capability. Sends the text to the default recipient(s).
 */
def deviceNotification(String text) {
    String subject = (defaultSubject ?: "Hubitat notification").toString()
    String format = (notificationFormat ?: "text").toString().toLowerCase()
    if (format == "html") {
        sendHtmlEmail(defaultRecipient, subject, text)
    } else {
        sendEmail(defaultRecipient, subject, text)
    }
}

def sendEmail(String to, String subject, String body) {
    deliver(to, subject, body, "Text")
}

def sendHtmlEmail(String to, String subject, String htmlBody) {
    deliver(to, subject, htmlBody, "HTML")
}

def sendTestEmail() {
    String stamp = new Date().format("yyyy-MM-dd HH:mm:ss", location?.timeZone ?: TimeZone.getTimeZone("UTC"))
    deviceNotification("Hubitat Microsoft Graph test message sent at ${stamp}.")
}

def refreshToken() {
    if (!settingsAreComplete()) {
        failSend("Cannot refresh token: driver settings are incomplete.")
        return
    }
    Map tokenResult = requestAccessToken(true)
    if (tokenResult.ok) {
        setStatus("ready", null)
        logInfo "Access token refreshed. Expires ${device.currentValue('tokenExpires')}."
    }
}

def clearToken() {
    clearTokenState("cleared by command")
    logInfo "Cached access token cleared."
}

private void deliver(String to, String subject, String body, String contentType) {
    if (!settingsAreComplete()) {
        failSend("Driver is not configured. Set tenant ID, client ID, client secret, sending mailbox, and default recipient.")
        return
    }

    List recipients = parseRecipients(to)
    if (!recipients) {
        failSend("No valid recipient address was provided.")
        return
    }
    if (recipients.size() > 50) {
        failSend("Too many recipients (${recipients.size()}). This driver sends at most 50 addresses per message.")
        return
    }

    String safeSubject = sanitizeHeader(subject ?: "")
    if (!safeSubject) {
        safeSubject = (defaultSubject ?: "Hubitat notification").toString()
    }
    String safeBody = body == null ? "" : body.toString()
    if (safeBody.length() > 100000) {
        failSend("Message body is longer than 100000 characters.")
        return
    }

    String mailboxError = validateMailbox(mailbox)
    if (mailboxError) {
        failSend(mailboxError)
        return
    }

    setStatus("sending", null)
    sendEvent(name: "lastRecipient", value: recipients.join(", "))
    sendEvent(name: "lastSubject", value: safeSubject)

    Map tokenResult = requestAccessToken(false)
    if (!tokenResult.ok) {
        failSend(tokenResult.error ?: "Could not obtain a Microsoft Graph access token.")
        return
    }

    Map sendResult = postSendMail(tokenResult.token, recipients, safeSubject, safeBody, contentType)
    if (!sendResult.ok && sendResult.httpStatus == 401) {
        logDebug "Graph returned 401. Requesting a new token and retrying once."
        clearTokenState("401 from sendMail")
        tokenResult = requestAccessToken(true)
        if (!tokenResult.ok) {
            failSend(tokenResult.error ?: "Token refresh after HTTP 401 failed.")
            return
        }
        sendResult = postSendMail(tokenResult.token, recipients, safeSubject, safeBody, contentType)
    }

    if (sendResult.ok) {
        String sentAt = new Date().format("yyyy-MM-dd HH:mm:ss", location?.timeZone ?: TimeZone.getTimeZone("UTC"))
        sendEvent(name: "lastSent", value: sentAt)
        sendEvent(name: "lastHttpStatus", value: "202")
        sendEvent(name: "lastError", value: "")
        setStatus("sent", null)
        logInfo "Graph accepted mail to ${recipients.join(', ')} (HTTP 202). Subject: ${safeSubject}"
    } else {
        sendEvent(name: "lastHttpStatus", value: (sendResult.httpStatus ?: "").toString())
        failSend(sendResult.error ?: "Microsoft Graph sendMail failed.")
    }
}

private Map requestAccessToken(boolean forceRefresh) {
    long skewMs = ((tokenRefreshSkew ?: 300) as int) * 1000L
    long expiresAt = (state.tokenExpiresAt ?: 0) as long
    String cached = state.accessToken
    if (!forceRefresh && cached && expiresAt > (now() + skewMs)) {
        logDebug "Using cached Graph access token."
        sendEvent(name: "tokenStatus", value: "cached")
        return [ok: true, token: cached]
    }

    String tenant = tenantId?.toString()?.trim()
    String form = [
        "client_id=${urlEncode(clientId?.toString()?.trim())}",
        "client_secret=${urlEncode(clientSecret?.toString())}",
        "scope=${urlEncode('https://graph.microsoft.com/.default')}",
        "grant_type=client_credentials"
    ].join("&")

    Map params = [
        uri: "https://login.microsoftonline.com/${urlEncode(tenant)}/oauth2/v2.0/token",
        requestContentType: "application/x-www-form-urlencoded",
        contentType: "application/json",
        body: form,
        timeout: httpTimeoutSeconds()
    ]

    Map outcome = [ok: false, error: "Token request did not return a response."]
    try {
        httpPost(params) { resp ->
            int status = responseStatus(resp)
            def data = responseData(resp)
            if (status == 200 && data instanceof Map && data.access_token) {
                int expiresIn = 3600
                try {
                    if (data.expires_in != null) {
                        expiresIn = data.expires_in as int
                    }
                } catch (ignored) {
                    expiresIn = 3600
                }
                if (expiresIn < 60) {
                    expiresIn = 60
                }
                long expiry = now() + (expiresIn * 1000L)
                state.accessToken = data.access_token.toString()
                state.tokenExpiresAt = expiry
                String expiryText = new Date(expiry).format("yyyy-MM-dd HH:mm:ss", location?.timeZone ?: TimeZone.getTimeZone("UTC"))
                sendEvent(name: "tokenStatus", value: forceRefresh || cached ? "refreshed" : "acquired")
                sendEvent(name: "tokenExpires", value: expiryText)
                logDebug "Acquired Graph access token. expires_in=${expiresIn}s."
                outcome = [ok: true, token: state.accessToken]
            } else {
                String detail = graphErrorText(data, status, "Token endpoint")
                sendEvent(name: "tokenStatus", value: "error")
                outcome = [ok: false, error: detail, httpStatus: status]
            }
        }
    } catch (Exception e) {
        int status = exceptionStatus(e)
        String detail = graphErrorText(exceptionData(e), status, "Token endpoint")
        if (!detail || detail == "Token endpoint returned HTTP ${status}.") {
            detail = "Token request failed: ${e.message}"
        }
        sendEvent(name: "tokenStatus", value: "error")
        sendEvent(name: "lastHttpStatus", value: status ? status.toString() : "")
        outcome = [ok: false, error: detail, httpStatus: status]
        logDebug "Token request exception: ${e.message}"
    }
    return outcome
}

private Map postSendMail(String token, List recipients, String subject, String body, String contentType) {
    String mailboxPath = urlEncode(mailbox.toString().trim()).replace("+", "%20")
    Map message = [
        subject: subject,
        body: [
            contentType: contentType,
            content: body
        ],
        toRecipients: recipients.collect { address ->
            [emailAddress: [address: address]]
        }
    ]

    String from = fromAddress?.toString()?.trim()
    if (from) {
        String fromError = validateMailbox(from)
        if (fromError) {
            return [ok: false, error: "From address is invalid: ${fromError}", httpStatus: 0]
        }
        Map fromEmail = [address: from]
        String display = fromName?.toString()?.trim()
        if (display) {
            fromEmail.name = sanitizeHeader(display)
        }
        message.from = [emailAddress: fromEmail]
    }

    Map payload = [
        message: message,
        saveToSentItems: saveToSentItems == true
    ]

    Map params = [
        uri: "https://graph.microsoft.com/v1.0/users/${mailboxPath}/sendMail",
        requestContentType: "application/json",
        contentType: "application/json",
        headers: [
            Authorization: "Bearer ${token}"
        ],
        body: payload,
        timeout: httpTimeoutSeconds()
    ]

    Map outcome = [ok: false, error: "sendMail did not return a response.", httpStatus: 0]
    try {
        httpPost(params) { resp ->
            int status = responseStatus(resp)
            if (status == 202 || status == 200) {
                outcome = [ok: true, httpStatus: status]
            } else {
                outcome = [ok: false, httpStatus: status, error: graphErrorText(responseData(resp), status, "sendMail")]
            }
        }
    } catch (Exception e) {
        int status = exceptionStatus(e)
        def data = exceptionData(e)
        String detail = graphErrorText(data, status, "sendMail")
        if (status == 0) {
            detail = "sendMail request failed: ${e.message}"
        }
        outcome = [ok: false, httpStatus: status, error: detail]
        logDebug "sendMail exception: ${e.message}"
    }
    return outcome
}

private boolean settingsAreComplete() {
    return tenantId && clientId && clientSecret && mailbox && defaultRecipient
}

private List parseRecipients(String raw) {
    if (!raw) {
        return []
    }
    List found = []
    raw.toString().split(/[,;]/).each { part ->
        String address = part?.toString()?.trim()
        if (!address) {
            return
        }
        if (address.contains("\r") || address.contains("\n") || address.contains(" ") || !address.contains("@")) {
            log.warn "Skipping invalid recipient: ${address}"
            return
        }
        if (!found.contains(address)) {
            found << address
        }
    }
    return found
}

private String validateMailbox(String value) {
    String text = value?.toString()?.trim()
    if (!text) {
        return "Sending mailbox is empty."
    }
    if (text.contains("\r") || text.contains("\n") || text.contains(" ") || text.contains("/") || text.contains("?")) {
        return "Sending mailbox or From address contains characters that are not allowed."
    }
    return null
}

private String sanitizeHeader(String value) {
    if (value == null) {
        return ""
    }
    return value.toString().replace("\r", " ").replace("\n", " ").trim()
}

private int httpTimeoutSeconds() {
    int timeout = 20
    try {
        if (httpTimeout) {
            timeout = httpTimeout as int
        }
    } catch (ignored) {
        timeout = 20
    }
    if (timeout < 5) {
        timeout = 5
    }
    if (timeout > 60) {
        timeout = 60
    }
    return timeout
}

private String urlEncode(String value) {
    if (value == null) {
        return ""
    }
    return URLEncoder.encode(value, "UTF-8")
}

private int responseStatus(resp) {
    try {
        if (resp?.status != null) {
            return resp.status as int
        }
    } catch (ignored) {
    }
    return 0
}

private def responseData(resp) {
    try {
        if (resp?.data != null) {
            return resp.data
        }
    } catch (ignored) {
    }
    try {
        return resp?.getData()
    } catch (ignored) {
        return null
    }
}

private int exceptionStatus(Exception e) {
    try {
        if (e?.statusCode != null) {
            return e.statusCode as int
        }
    } catch (ignored) {
    }
    try {
        def response = e?.response
        if (response?.status != null) {
            return response.status as int
        }
    } catch (ignored) {
    }
    String message = e?.message ?: ""
    def matcher = (message =~ /\b([45]\d\d)\b/)
    if (matcher.find()) {
        return matcher.group(1) as int
    }
    return 0
}

private def exceptionData(Exception e) {
    try {
        def response = e?.response
        if (response?.data != null) {
            return response.data
        }
    } catch (ignored) {
    }
    return null
}

private String graphErrorText(data, int status, String where) {
    String code = null
    String message = null
    if (data instanceof Map) {
        if (data.error instanceof Map) {
            code = data.error.code?.toString()
            message = data.error.message?.toString()
        } else {
            code = data.error?.toString()
            message = data.error_description?.toString() ?: data.message?.toString()
        }
    } else if (data) {
        message = data.toString()
    }
    StringBuilder text = new StringBuilder()
    text.append(where)
    if (status) {
        text.append(" returned HTTP ").append(status)
    } else {
        text.append(" failed")
    }
    if (code) {
        text.append(" (").append(code).append(")")
    }
    if (message) {
        String clipped = message.length() > 400 ? message.substring(0, 400) : message
        text.append(": ").append(clipped)
    } else {
        text.append(".")
    }
    if (status == 401) {
        text.append(" The access token was rejected.")
    } else if (status == 403) {
        text.append(" Check Mail.Send, admin consent, and that the app is allowed to send as this mailbox.")
    } else if (status == 404) {
        text.append(" The sending mailbox was not found. Use the mailbox user principal name or object id.")
    } else if (status == 429) {
        text.append(" Microsoft Graph throttled the request. Wait and send again.")
    }
    return text.toString()
}

private void clearTokenState(String reason) {
    state.remove("accessToken")
    state.remove("tokenExpiresAt")
    sendEvent(name: "tokenStatus", value: "none")
    sendEvent(name: "tokenExpires", value: "")
    logDebug "Token cache cleared: ${reason}"
}

private void setStatus(String value, String error) {
    sendEvent(name: "status", value: value)
    if (error != null) {
        sendEvent(name: "lastError", value: error)
    }
}

private void failSend(String error) {
    setStatus("error", error)
    log.error error
}

private void logDebug(String message) {
    if (logEnable) {
        log.debug message
    }
}

private void logInfo(String message) {
    if (txtEnable) {
        log.info message
    }
}

def parse(String description) {
    logDebug "parse ignored: ${description}"
}
