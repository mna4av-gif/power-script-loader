// ==UserScript==
// @name         Power Script Loader
// @namespace    power-scripts-loader
// @version      1.15.01
// @updateURL    https://raw.githubusercontent.com/mna4av-gif/power-script-loader/main/power-script-loader.user.js
// @downloadURL  https://raw.githubusercontent.com/mna4av-gif/power-script-loader/main/power-script-loader.user.js
// @description  Loads Power Script TSS and Power Script ExpertApp from the team's private GitHub repositories and checks for new versions every hour. Managers with the add-ons code also get the encrypted Expert App Addons.
// @author       Bernardo Vieira & António Maia
// @match        https://app-tss-portal-prod.azurewebsites.net/*
// @match        https://remotediagnostic-expert-dashboard.bosch.tech/*
// @match        https://remotediagnostic-expert-dashboard-na.bosch.tech/*
// @match        https://rds-virtualengineer-dev.azurewebsites.net/dtcscan*
// @grant        GM_xmlhttpRequest
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @grant        GM_openInTab
// @grant        GM_registerMenuCommand
// @grant        GM_addStyle
// @grant        GM_notification
// @grant        GM_addElement
// @grant        window.close
// @grant        unsafeWindow
// @connect      api.github.com
// @connect      sharepoint.com
// @connect      rdshub.tugapt.nl
// @run-at       document-start
// ==/UserScript==

(function() {
    'use strict';

    const LOADER_VERSION = '1.15.01';
    // Which team's version this Loader belongs to. The scripts read it as PowerScriptLoader.profile ('eu' = nothing locked).
    // The UK Loader is made from this file by a build script, which changes this line, the repository and the addresses of the EU-only services.
    const PROFILE = 'eu';
    // Power Script TSS also runs on the Virtual Engineer scan page (its DTC importer's "bridge"), so that page is
    // served by the same saved copy of the TSS script.
    const BRIDGE_HOST = 'rds-virtualengineer-dev.azurewebsites.net';
    // RDS Hub (Boschie): the TSS script may ask it for a car's calibration information, and nothing else.
    const RDS_HUB_LOOKUP_URL = 'https://rdshub.tugapt.nl/api/tss/lookup';
    const RDS_HUB_ALLOWED_HEADERS = ['accept', 'content-type', 'x-rds-key'];
    const GITHUB_OWNER = 'mna4av-gif';
    // Tried in this order. The first repository the access key can read decides the channel.
    // Development versions are tested locally, installed directly in Tampermonkey, so there is no dev repository.
    // repos: the current name first, then the name used before the repositories were renamed (a missing repository
    // answers 404, so the next name is tried). The old names can be removed once every key reads the new ones.
    const CHANNELS = [
        { id: 'beta', repos: ['power-scripts-beta-eu', 'power-scripts-beta'] },
        { id: 'public', repos: ['power-scripts-public-eu', 'power-scripts-release'] }
    ];
    // The file name is the name of the script file at the root of each repository.
    // runInPage: the ExpertApp page's security policy (CSP) blocks running downloaded code inside Tampermonkey,
    // but allows inline scripts, so that script is added to the page as a <script> element instead.
    // A script run this way only gets unsafeWindow and window.close (through the loader), not the GM_ functions.
    // dataFiles: JSON files in the same repository, checked together with the script and given to it as
    // PowerScriptLoader.data.<id>, so they can change without a new script version.
    // sharePointLists: the only SharePoint lists the script may reach through the loader (readOnly: no changes).
    const SCRIPTS = [
        {
            id: 'tss', name: 'Power Script TSS', file: 'Power Script TSS.js', hosts: ['app-tss-portal-prod.azurewebsites.net', BRIDGE_HOST], runInPage: false,
            // Short notes about each version, shown by the Patch notes button (same file for both scripts).
            dataFiles: [{ id: 'patchNotes', file: 'patch-notes.json' }],
            sharePointLists: [
                { title: 'ExpertApp Ticket Notes', readOnly: false },
                // Managers-only list: which agent works on which ticket (written by the TSS script, one row per Session ID).
                { title: 'Ticket Agent Activity', readOnly: false },
                { title: 'ExpertApp Agent Activity', readOnly: false }
            ]
        },
        {
            id: 'expertapp', name: 'Power Script ExpertApp', file: 'Power Script ExpertApp.js', hosts: ['remotediagnostic-expert-dashboard.bosch.tech', 'remotediagnostic-expert-dashboard-na.bosch.tech'], runInPage: true,
            sharePointLists: [
                { title: 'ExpertApp Tool Queue', readOnly: false },
                { title: 'ExpertApp Tool Contacts', readOnly: true },
                { title: 'ExpertApp Tool Suggestions', readOnly: true },
                { title: 'ExpertApp Tool Groups', readOnly: true },
                // Shared Session ID colors (the same list as the TSS ticket notes).
                { title: 'ExpertApp Ticket Notes', readOnly: false },
                // For the managers' Addons panel (read, and clean up old rows). Colleagues cannot read it anyway: the list
                // only shows each agent the rows they created.
                { title: 'Ticket Agent Activity', readOnly: false },
                { title: 'ExpertApp Agent Activity', readOnly: false }
            ],
            // The tool contacts and suggestions come from SharePoint lists; only the patch notes are downloaded as a file.
            dataFiles: [{ id: 'patchNotes', file: 'patch-notes.json' }]
        }
    ];
    const PAGE_STARTED_ATTRIBUTE = 'data-power-script-loader-started';
    const PAGE_ERROR_ATTRIBUTE = 'data-power-script-loader-error';
    const PAGE_CLOSE_TAB_EVENT = 'power-script-loader-close-tab';
    const KEY_STORAGE = 'accessKey';
    const CHANNEL_STORAGE = 'channel';
    const LOG_PREFIX = '[Power Script Loader]';
    const REQUEST_TIMEOUT_MS = 20000;
    const NO_KEY_STATUS = -1;
    // SharePoint access, with the agent's own Microsoft 365 login. Only the API addresses of the lists named in
    // the script's sharePointLists are allowed, with a few headers; anything else is refused.
    // - ExpertApp (tool queue): the script runs inside the page, which cannot reach SharePoint, so it asks the
    //   loader through page events.
    // - TSS (ticket notes): the script runs inside Tampermonkey and receives a GM_xmlhttpRequest that has the
    //   same limits.
    const QUEUE_REQUEST_EVENT = 'power-script-queue-request';
    const QUEUE_RESPONSE_EVENT = 'power-script-queue-response';
    const escapePattern = text => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const listPathPart = list => `getbytitle('${encodeURIComponent(list.title)}')`;
    const QUEUE_ALLOWED_HEADERS = ['accept', 'content-type', 'x-requestdigest', 'x-http-method', 'if-match'];

    const script = SCRIPTS.find(item => item.hosts.includes(location.hostname));
    if (!script) return;
    // On the scan page the loader only starts the saved copy: no key prompt, update check, menu or notice (the ticket page does those).
    const isBridgePage = location.hostname === BRIDGE_HOST;
    const SHAREPOINT_LIST_TITLES = script.sharePointLists.map(list => escapePattern(encodeURIComponent(list.title))).join('|');
    const SHAREPOINT_URL_PATTERN = new RegExp(
        '^https://[a-z0-9-]+\\.sharepoint\\.com/(?:sites|teams|personal)/[^?#]+?/_api/' +
        "(?:contextinfo$|web/currentuser(?:\\?[^#]*)?$|web/lists/getbytitle\\('(?:" + SHAREPOINT_LIST_TITLES + ")'\\)/(?:items(?:\\(\\d+\\))?|fields)(?:\\?[^#]*)?$)", 'i');
    const READ_ONLY_PATHS = script.sharePointLists.filter(list => list.readOnly).map(list => listPathPart(list).toLowerCase());
    // Key prompts, update checks, menus and notices only happen in the main page, not in embedded frames.
    const isTopFrame = window.top === window.self && !isBridgePage;
    let started = false;

    // Each script keeps its own copy, version, ETag and check date, for example "tss:code".
    const readScriptValue = (name, fallback) => GM_getValue(`${script.id}:${name}`, fallback);
    const writeScriptValue = (name, value) => GM_setValue(`${script.id}:${name}`, value);
    // The key has no spaces or line breaks: ones that came in with the copy (a key often breaks across two lines) are removed.
    const readKey = () => String(GM_getValue(KEY_STORAGE, '') || '').replace(/\s+/g, '');

    function askForKey() {
        const key = (prompt(`Power Script Loader\n\nPaste your Power Script access key for ${script.name}:`) || '').replace(/\s+/g, '');
        if (key) GM_setValue(KEY_STORAGE, key);
        return key;
    }

    // Reads the values of one field (@version, @match, @run-at) from the script's ==UserScript== header.
    function readHeaderValues(code, field) {
        const header = (/\/\/\s*==UserScript==([\s\S]*?)\/\/\s*==\/UserScript==/.exec(code) || [])[1] || '';
        const pattern = new RegExp(`^\\s*//\\s*@${field}\\s+(.+?)\\s*$`, 'gm');
        return Array.from(header.matchAll(pattern), match => match[1]);
    }

    const readVersion = code => readHeaderValues(code, 'version')[0] || '';

    // Applies the script's own @match lines, so each script still runs only on the pages it was written for.
    function matchesPage(code) {
        const patterns = readHeaderValues(code, 'match');
        if (!patterns.length) return true;
        return patterns.some(pattern => {
            const source = pattern.split('*').map(part => part.replace(/[.+?^${}()|[\]\\]/g, '\\$&')).join('.*');
            return new RegExp(`^${source}$`).test(location.href);
        });
    }

    // A small notice in the corner of the page. Click to close. With an action, a button is added and the notice stays
    // until it is closed.
    function showToast(message, isError, action) {
        if (!isTopFrame) return;
        const show = () => {
            const toast = document.createElement('div');
            const text = document.createElement('div');
            text.textContent = message;
            toast.appendChild(text);
            toast.setAttribute('role', 'status');
            toast.title = 'Click to close';
            Object.assign(toast.style, {
                position: 'fixed', right: '16px', bottom: '16px', zIndex: '2147483647', maxWidth: '380px',
                padding: '10px 14px', borderRadius: '8px', background: isError ? '#8a1c1c' : '#1f2937', color: '#fff',
                font: '13px/1.4 system-ui, -apple-system, Segoe UI, sans-serif', boxShadow: '0 4px 16px rgba(0,0,0,.3)',
                whiteSpace: 'pre-line', cursor: 'pointer'
            });
            if (action) {
                const button = document.createElement('button');
                button.type = 'button';
                button.textContent = action.label;
                Object.assign(button.style, {
                    marginTop: '8px', padding: '5px 12px', border: '0', borderRadius: '6px', background: '#0b6fd1',
                    color: '#fff', font: 'inherit', cursor: 'pointer'
                });
                button.addEventListener('click', event => { event.stopPropagation(); action.run(toast); });
                toast.appendChild(button);
            }
            toast.addEventListener('click', () => toast.remove());
            document.body.appendChild(toast);
            if (!action) setTimeout(() => toast.remove(), isError ? 20000 : 8000);
        };
        if (document.body) show(); else document.addEventListener('DOMContentLoaded', show, { once: true });
    }

    function reportStartFailure(message, error, name = script.name) {
        console.error(LOG_PREFIX, `${name} failed to start: ${message}`, error || '');
        showToast(`${name} failed to start: ${message}`, true);
    }

    // DTC importer: the ticket page and the scan page pass screenshots to each other through Tampermonkey's shared
    // storage. The loader's own storage also holds the GitHub access key, so the script only gets functions that
    // reach the importer's own keys, open only the scan page, and add only a <script> (on the scan page).
    const BRIDGE_KEY_PATTERN = /^(?:powerScriptTssDtcScan[A-Za-z]+|powerScriptTssRdsHubKey)$/;
    const BRIDGE_PAGE_PATTERN = new RegExp(`^https://${escapePattern(BRIDGE_HOST)}/dtcscan(?:[/?#]|$)`);
    const checkBridgeKey = key => {
        if (!BRIDGE_KEY_PATTERN.test(String(key))) throw new Error('Power Script Loader refused this storage key.');
        return String(key);
    };
    const bridgeGetValue = (key, fallback) => GM_getValue(checkBridgeKey(key), fallback);
    const bridgeSetValue = (key, value) => GM_setValue(checkBridgeKey(key), value);
    const bridgeAddValueChangeListener = (key, callback) => GM_addValueChangeListener(checkBridgeKey(key), callback);
    const bridgeRemoveValueChangeListener = id => GM_removeValueChangeListener(id);
    function bridgeOpenInTab(url) {
        if (!BRIDGE_PAGE_PATTERN.test(String(url))) throw new Error('Power Script Loader refused to open this address.');
        return GM_openInTab(String(url), { active: false, insert: true, setParent: true });
    }
    // Only an inline <script> (its text, nothing else: no src, no other attributes), and only for the TSS script: on the scan
    // page (DTC bridge) and on the portal page (the chat reader that listens to the portal's own answers).
    function bridgeAddElement(tag, attributes) {
        const onlyText = attributes && typeof attributes.textContent === 'string' && Object.keys(attributes).every(key => key === 'textContent');
        if (tag !== 'script' || !onlyText || script.id !== 'tss') throw new Error('Power Script Loader refused to add this element.');
        return GM_addElement(tag, attributes);
    }

    // Runs the code inside Tampermonkey, with the same Tampermonkey functions it would get as a normal installed script
    // (the storage, tab and element functions are the limited ones above).
    function runInSandbox(code, loaderInfo) {
        try {
            new Function('window', 'unsafeWindow', 'GM_addStyle', 'GM_notification', 'GM_xmlhttpRequest',
                'GM_getValue', 'GM_setValue', 'GM_addValueChangeListener', 'GM_removeValueChangeListener', 'GM_openInTab', 'GM_addElement',
                'PowerScriptLoader',
                `${code}\n//# sourceURL=${encodeURI(script.file)}`)(window, unsafeWindow, GM_addStyle, GM_notification, restrictedSharePointRequest,
                bridgeGetValue, bridgeSetValue, bridgeAddValueChangeListener, bridgeRemoveValueChangeListener, bridgeOpenInTab, bridgeAddElement,
                loaderInfo);
        } catch (error) {
            reportStartFailure(error.message, error);
        }
    }

    // Runs the code in the page itself, as an inline <script>. unsafeWindow is the page window there, and
    // window.close() is passed to the loader, because only Tampermonkey may close a tab the script did not open.
    // target: which script this is. The add-ons use their own marker attributes, so they never get mixed up
    // with the ExpertApp script's start check.
    function runInPage(code, loaderInfo, target = { file: script.file, name: script.name, suffix: '' }) {
        const root = document.documentElement;
        const startedAttribute = PAGE_STARTED_ATTRIBUTE + target.suffix;
        const errorAttribute = PAGE_ERROR_ATTRIBUTE + target.suffix;
        root.removeAttribute(startedAttribute);
        root.removeAttribute(errorAttribute);
        if (!target.suffix) document.addEventListener(PAGE_CLOSE_TAB_EVENT, () => window.close());

        // If the page still blocks it, the console shows which rule did it, to help fix the loader.
        const logViolation = event => {
            if (event.violatedDirective && event.violatedDirective.startsWith('script-src')) {
                console.warn(LOG_PREFIX, `Blocked by the page rule "${event.violatedDirective}". Full policy: ${event.originalPolicy}`);
            }
        };
        document.addEventListener('securitypolicyviolation', logViolation);
        setTimeout(() => document.removeEventListener('securitypolicyviolation', logViolation), 5000);

        const source = `(function() {
    const root = document.documentElement;
    root.setAttribute(${JSON.stringify(startedAttribute)}, '1');
    window.close = function() { document.dispatchEvent(new CustomEvent(${JSON.stringify(PAGE_CLOSE_TAB_EVENT)})); };
    try {
        (function(unsafeWindow, PowerScriptLoader) {
${code}
        })(window, Object.freeze(${JSON.stringify(loaderInfo)}));
    } catch (error) {
        root.setAttribute(${JSON.stringify(errorAttribute)}, String((error && error.message) || error));
        console.error(error);
    }
})();
//# sourceURL=${encodeURI(target.file)}`;

        // GM_addElement lets Tampermonkey add the <script> even when the page's security policy (CSP) blocks inline scripts.
        try {
            const element = GM_addElement(root, 'script', { textContent: source });
            if (element) element.remove();
        } catch (error) {
            reportStartFailure(`could not add the script to the page: ${error.message}`, error, target.name);
            return;
        }

        const readResult = () => {
            if (!root.hasAttribute(startedAttribute)) return false;
            if (root.hasAttribute(errorAttribute)) reportStartFailure(root.getAttribute(errorAttribute), undefined, target.name);
            root.removeAttribute(startedAttribute);
            root.removeAttribute(errorAttribute);
            return true;
        };
        // The script normally runs as soon as it is added; give it a moment in case Tampermonkey adds it later.
        if (!readResult()) {
            setTimeout(() => {
                if (!readResult()) reportStartFailure('the page blocked the script (security policy). See the console (F12) for details.', undefined, target.name);
            }, 1000);
        }
    }

    // Checks a SharePoint request against the script's lists. Returns { error } or the headers that may be sent.
    function checkSharePointRequest(method, url, rawHeaders) {
        // Read-only lists are only read; every change goes to the script's own list.
        // The list's columns (/fields) can be read, never changed.
        const readOnlyViolation = method !== 'GET' &&
            (READ_ONLY_PATHS.some(part => url.toLowerCase().includes(part)) || /\/fields(?:\?|$)/i.test(url));
        if (!['GET', 'POST'].includes(method) || !SHAREPOINT_URL_PATTERN.test(url) || readOnlyViolation) {
            console.warn(LOG_PREFIX, 'Refused a SharePoint request to an address that is not one of the script\'s lists.', url);
            return { error: 'Power Script Loader refused this request: it is not one of the script\'s SharePoint lists.' };
        }
        const headers = {};
        for (const [name, value] of Object.entries(rawHeaders || {})) {
            if (!QUEUE_ALLOWED_HEADERS.includes(name.toLowerCase())) continue;
            if (name.toLowerCase() === 'x-http-method' && !['MERGE', 'DELETE'].includes(String(value).toUpperCase())) continue;
            headers[name] = String(value);
        }
        return { headers };
    }

    // SharePoint sometimes does not sign the agent in by itself (the SharePoint session of the browser expired), and every
    // request then fails until someone opens the SharePoint site. When that happens the loader opens the site in a tab
    // behind the current one, which lets the browser sign in with the Microsoft account by itself, closes that tab after
    // a few seconds and sends the request again. It tries once every few minutes; if the sign-in still does not happen
    // (the Microsoft login needs a password), a notice tells the agent to open SharePoint.
    const SIGN_IN_PAUSE_MS = 3 * 60 * 1000;
    const SIGN_IN_PAGE_PATTERN = /^https:\/\/login\.(?:microsoftonline|microsoft|live)\.com\//i;
    let signInRecovery = null;
    // Every open portal tab runs its own copy of the loader, so the times of the last try and of the last window are kept
    // in the shared Tampermonkey storage: only one tab opens the SharePoint tab or shows the window, not all of them.
    const sharedTime = name => Number(GM_getValue('signIn:' + name, 0)) || 0;
    const setSharedTime = (name, value) => GM_setValue('signIn:' + name, value);

    const siteOfRequest = url => (/^(https:\/\/[a-z0-9-]+\.sharepoint\.com\/(?:sites|teams|personal)\/[^/?#]+)/i.exec(url) || [])[1] || '';
    // 401, 403 (SharePoint answers "Attempted to perform an unauthorized operation" in JSON when the browser is not signed in),
    // or an answer that comes from the Microsoft login page. A real lack of access also gives 403, but trying once more
    // every few minutes costs nothing.
    const needsSignIn = response => response.status === 401 || response.status === 403 ||
        SIGN_IN_PAGE_PATTERN.test(String(response.finalUrl || ''));

    // Opens the site in a background tab and, every few seconds, tries the request again (the probe) until SharePoint
    // accepts it (the browser signed in) or about 12 seconds pass. Then closes the tab. Resolves true when signed in,
    // false when it did not work or when it is too soon to try again.
    const SIGN_IN_PROBE_EVERY_MS = 3000;
    const SIGN_IN_PROBES = 4;
    function recoverSharePointSignIn(siteUrl, probe) {
        if (signInRecovery) return signInRecovery;
        if (!siteUrl || Date.now() - sharedTime('lastTry') < SIGN_IN_PAUSE_MS) return Promise.resolve(false);
        setSharedTime('lastTry', Date.now());
        setSharedTime('busyUntil', Date.now() + 20000);
        console.info(LOG_PREFIX, 'SharePoint did not accept the request (not signed in). Opening the site in the background to sign in.');
        signInRecovery = (async () => {
            let tab = null;
            try {
                tab = GM_openInTab(siteUrl + '/', { active: false, insert: true, setParent: true });
            } catch (error) {
                console.warn(LOG_PREFIX, 'Could not open the SharePoint tab.', error);
                return false;
            }
            let signedIn = false;
            for (let attempt = 1; attempt <= SIGN_IN_PROBES && !signedIn; attempt++) {
                await new Promise(resolve => setTimeout(resolve, SIGN_IN_PROBE_EVERY_MS));
                signedIn = !needsSignIn(await probe());
            }
            try { tab && tab.close(); } catch (error) { /* already closed */ }
            console.info(LOG_PREFIX, signedIn ? 'SharePoint accepted the request again.' : 'SharePoint still refuses the request after the background sign-in.');
            return signedIn;
        })().finally(() => { signInRecovery = null; setSharedTime('busyUntil', 0); });
        return signInRecovery;
    }

    // When the automatic sign-in did not work, a window in the middle of the page asks the agent to confirm the login:
    // the button opens the SharePoint site in a new tab; meanwhile the loader keeps checking, and the window says
    // "signed in" and closes by itself as soon as SharePoint accepts the requests again.
    let signInDialog = null;
    function showSignInDialog(siteUrl, probe) {
        if (!isTopFrame || signInDialog) return;
        const build = () => {
            const overlay = document.createElement('div');
            Object.assign(overlay.style, {
                position: 'fixed', inset: '0', zIndex: '2147483647', background: 'rgba(15,23,42,.55)',
                display: 'flex', alignItems: 'center', justifyContent: 'center',
                font: '14px/1.5 system-ui, -apple-system, Segoe UI, sans-serif'
            });
            const box = document.createElement('div');
            Object.assign(box.style, {
                width: 'min(440px, 90vw)', background: '#fff', color: '#1f2937', borderRadius: '12px', padding: '22px 24px',
                boxShadow: '0 12px 40px rgba(0,0,0,.35)', borderTop: '5px solid #d97706'
            });
            const title = document.createElement('div');
            Object.assign(title.style, { fontSize: '17px', fontWeight: '600', marginBottom: '8px' });
            title.textContent = 'SharePoint sign-in needed';
            const text = document.createElement('div');
            text.textContent = 'The team lists (notes, agent activity, queue) cannot be reached because SharePoint did not sign you in. Click the button, choose your account if asked, and wait for the page to load. This window closes by itself when it works.';
            const status = document.createElement('div');
            Object.assign(status.style, { marginTop: '10px', fontSize: '13px', color: '#6b7280' });
            const buttons = document.createElement('div');
            Object.assign(buttons.style, { display: 'flex', gap: '10px', justifyContent: 'flex-end', marginTop: '16px' });
            const makeButton = (label, primary) => {
                const button = document.createElement('button');
                button.type = 'button';
                button.textContent = label;
                Object.assign(button.style, {
                    padding: '8px 16px', borderRadius: '8px', cursor: 'pointer', font: 'inherit', fontWeight: '600',
                    border: primary ? 'none' : '1px solid #d1d5db', background: primary ? '#2563eb' : '#fff', color: primary ? '#fff' : '#374151'
                });
                return button;
            };
            const openButton = makeButton('Open SharePoint and sign in', true);
            const closeButton = makeButton('Close', false);
            buttons.append(closeButton, openButton);
            box.append(title, text, status, buttons);
            overlay.appendChild(box);
            document.body.appendChild(overlay);
            signInDialog = overlay;

            let timer = null;
            const close = () => { clearInterval(timer); overlay.remove(); signInDialog = null; };
            closeButton.addEventListener('click', close);
            openButton.addEventListener('click', () => {
                try { GM_openInTab(siteUrl + '/', { active: true, insert: true }); } catch (error) { window.open(siteUrl + '/', '_blank'); }
                status.textContent = 'Waiting for the sign-in… (checking every few seconds)';
                clearInterval(timer);
                let checking = false;
                timer = setInterval(async () => {
                    if (checking) return;
                    checking = true;
                    try {
                        if (!needsSignIn(await probe())) {
                            clearInterval(timer);
                            title.textContent = 'Signed in ✔';
                            text.textContent = 'SharePoint accepted the sign-in. The lists will work again within a minute.';
                            status.textContent = '';
                            buttons.remove();
                            box.style.borderTopColor = '#16a34a';
                            setTimeout(close, 3500);
                        }
                    } finally { checking = false; }
                }, 4000);
            });
        };
        if (document.body) build(); else document.addEventListener('DOMContentLoaded', build, { once: true });
    }

    // Sends a SharePoint request. When it fails because the agent is not signed in, signs in (see above) and sends it again once.
    function requestSharePoint(details, handlers, attempt = 0) {
        const probe = () => new Promise(resolve => GM_xmlhttpRequest({
            ...details, onload: resolve, onerror: () => resolve({ status: 0 }), ontimeout: () => resolve({ status: 0 })
        }));
        const notify = () => {
            // Not while another tab is signing in, and only from a tab the agent is looking at.
            if (Date.now() < sharedTime('busyUntil') || document.visibilityState !== 'visible') return;
            if (Date.now() - sharedTime('lastNotice') > SIGN_IN_PAUSE_MS) {
                setSharedTime('lastNotice', Date.now());
                showSignInDialog(siteOfRequest(details.url), probe);
            }
        };
        return GM_xmlhttpRequest({
            ...details,
            onload: response => {
                if (needsSignIn(response)) {
                    if (attempt === 0) {
                        recoverSharePointSignIn(siteOfRequest(details.url), probe).then(signedIn => {
                            if (signedIn) requestSharePoint(details, handlers, 1);
                            else {
                                notify();
                                if (handlers.onload) handlers.onload(response);
                            }
                        });
                        return;
                    }
                    notify();
                }
                if (handlers.onload) handlers.onload(response);
            },
            onerror: handlers.onerror,
            ontimeout: handlers.ontimeout
        });
    }

    // ExpertApp: answers the script's requests, which arrive as page events.
    function startQueueBridge() {
        document.addEventListener(QUEUE_REQUEST_EVENT, event => {
            let request;
            try { request = JSON.parse(event.detail); } catch (error) { return; }
            if (!request || typeof request.id !== 'string') return;
            const reply = detail => document.dispatchEvent(new CustomEvent(QUEUE_RESPONSE_EVENT, {
                detail: JSON.stringify({ id: request.id, ...detail })
            }));
            const method = String(request.method || '').toUpperCase();
            const url = String(request.url || '');
            const check = checkSharePointRequest(method, url, request.headers);
            if (check.error) {
                reply({ error: check.error });
                return;
            }
            requestSharePoint({
                method,
                url,
                headers: check.headers,
                data: typeof request.data === 'string' ? request.data : undefined,
                timeout: REQUEST_TIMEOUT_MS
            }, {
                onload: response => reply({ status: response.status, text: response.responseText, finalUrl: response.finalUrl }),
                onerror: () => reply({ error: 'Could not reach SharePoint. Check the network connection.' }),
                ontimeout: () => reply({ error: 'SharePoint did not answer in time.' })
            });
        });
    }

    // TSS: the RDS Hub lookup. Only a POST to the lookup address, only the headers above, and the body is rebuilt here
    // with the car and the year only (never a VIN or anything else the script might add).
    function restrictedRdsHubRequest(details) {
        const fail = message => { if (typeof details?.onerror === 'function') details.onerror({ error: message }); };
        let payload;
        try { payload = JSON.parse(String(details?.data || '')); } catch (error) { payload = null; }
        if (!payload || typeof payload.car !== 'string' || !payload.car.trim()) {
            fail('Power Script Loader refused this request: the RDS Hub lookup needs a car.');
            return undefined;
        }
        const headers = {};
        for (const [name, value] of Object.entries(details?.headers || {})) {
            if (RDS_HUB_ALLOWED_HEADERS.includes(name.toLowerCase())) headers[name] = String(value);
        }
        return GM_xmlhttpRequest({
            method: 'POST',
            url: RDS_HUB_LOOKUP_URL,
            headers,
            data: JSON.stringify({ car: payload.car, year: typeof payload.year === 'string' ? payload.year : '' }),
            timeout: Math.min(Number(details.timeout) || REQUEST_TIMEOUT_MS, REQUEST_TIMEOUT_MS),
            onload: details.onload,
            onerror: details.onerror,
            ontimeout: details.ontimeout
        });
    }

    // TSS: the GM_xmlhttpRequest the script receives. It reaches the script's SharePoint lists and the RDS Hub lookup.
    function restrictedSharePointRequest(details) {
        const method = String(details?.method || 'GET').toUpperCase();
        const url = String(details?.url || '');
        if (script.id === 'tss' && method === 'POST' && url === RDS_HUB_LOOKUP_URL) return restrictedRdsHubRequest(details);
        const check = checkSharePointRequest(method, url, details?.headers);
        if (check.error) {
            if (typeof details?.onerror === 'function') details.onerror({ error: check.error });
            return undefined;
        }
        return requestSharePoint({
            method,
            url,
            headers: check.headers,
            data: typeof details.data === 'string' ? details.data : undefined,
            timeout: Math.min(Number(details.timeout) || REQUEST_TIMEOUT_MS, REQUEST_TIMEOUT_MS)
        }, { onload: details.onload, onerror: details.onerror, ontimeout: details.ontimeout });
    }

    // Starts the script at the moment its own @run-at asks for.
    let runningVersion = '';
    function startScript(code, channel) {
        if (started || !matchesPage(code)) return;
        // A script can say which Loader it needs at least (// @minLoader 1.11). An older Loader does not start it and
        // asks for the update instead. (Loaders older than 1.11 do not know this line.)
        const minLoader = readHeaderValues(code, 'minLoader')[0];
        if (minLoader && isNewerVersion(minLoader, LOADER_VERSION)) {
            blockUntilLoaderUpdated(minLoader);
            return;
        }
        started = true;
        runningVersion = readVersion(code);
        if (script.id === 'expertapp' && isTopFrame) startQueueBridge();
        const loaderInfo = Object.freeze({
            loaderVersion: LOADER_VERSION, profile: PROFILE, channel, version: readVersion(code), data: readDataFiles(),
            rdsHub: script.id === 'tss',
            queueBridge: script.id === 'expertapp' && isTopFrame
        });
        const run = () => (script.runInPage ? runInPage(code, loaderInfo) : runInSandbox(code, loaderInfo));
        const runAt = readHeaderValues(code, 'run-at')[0] || 'document-end';
        if (runAt !== 'document-start' && document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', run, { once: true });
        } else {
            run();
        }
    }

    // Asks GitHub for a file. With an ETag, GitHub answers 304 and sends nothing when the file did not change.
    function requestFile(repo, file, etag) {
        return new Promise(resolve => {
            const headers = {
                Authorization: `Bearer ${readKey()}`,
                Accept: 'application/vnd.github.raw',
                'X-GitHub-Api-Version': '2022-11-28'
            };
            if (etag) headers['If-None-Match'] = etag;
            const failed = () => resolve({ status: 0, text: '', etag: '' });
            GM_xmlhttpRequest({
                method: 'GET',
                url: `https://api.github.com/repos/${GITHUB_OWNER}/${repo}/contents/${encodeURIComponent(file)}`,
                headers,
                responseType: 'arraybuffer',
                timeout: REQUEST_TIMEOUT_MS,
                onload: response => {
                    const etagMatch = /^etag:\s*(.+)$/im.exec(response.responseHeaders || '');
                    const text = response.status === 200 && response.response
                        ? new TextDecoder('utf-8').decode(response.response)
                        : '';
                    resolve({ status: response.status, text, etag: etagMatch ? etagMatch[1].trim() : '' });
                },
                onerror: failed,
                ontimeout: failed
            });
        });
    }

    // Tries the saved channel first, then the others in order. A 404 means "this key cannot read that repository".
    async function downloadLatest(etag, file = script.file) {
        const savedChannel = GM_getValue(CHANNEL_STORAGE, '');
        const ordered = [
            ...CHANNELS.filter(channel => channel.id === savedChannel),
            ...CHANNELS.filter(channel => channel.id !== savedChannel)
        ];
        let lastStatus = 404;
        for (const channel of ordered) {
            let stop = false;
            for (const repo of channel.repos) {
                const result = await requestFile(repo, file, channel.id === savedChannel ? etag : '');
                if (result.status === 200 || result.status === 304) {
                    if (channel.id !== savedChannel) GM_setValue(CHANNEL_STORAGE, channel.id);
                    return { ...result, channel: channel.id, repo };
                }
                lastStatus = result.status;
                if (result.status !== 404) { stop = true; break; }
            }
            if (stop) break;
        }
        return { status: lastStatus, text: '', etag: '', channel: '', repo: '' };
    }

    function describeError(status) {
        if (status === NO_KEY_STATUS) return 'No access key is set. Use the Tampermonkey menu: Power Script Loader → Set access key.';
        if (status === 0) return 'Could not reach GitHub. Check the network connection.';
        if (status === 401) return 'The access key is invalid or has expired. Ask for a new key, then use the Tampermonkey menu: Power Script Loader → Set access key.';
        if (status === 403) return 'GitHub refused the request (no permission, or too many requests). Try again later.';
        if (status === 404) return `The access key cannot read "${script.file}" in any Power Script repository.`;
        return `GitHub answered HTTP ${status}.`;
    }

    // The saved copy of each data file, as { id: value }. Files never downloaded are left out.
    function readDataFiles() {
        const data = {};
        for (const dataFile of script.dataFiles) {
            const value = readScriptValue(`data:${dataFile.id}`, null);
            if (value !== null) data[dataFile.id] = value;
        }
        return data;
    }

    // Downloads each data file from the same repository as the script, only if it changed.
    // A missing or broken file keeps the previous copy, and the script falls back to its own built-in data.
    async function updateDataFiles(repo) {
        if (!repo) return;
        for (const dataFile of script.dataFiles) {
            const hasCopy = readScriptValue(`data:${dataFile.id}`, null) !== null;
            const result = await requestFile(repo, dataFile.file, hasCopy ? readScriptValue(`dataEtag:${dataFile.id}`, '') : '');
            if (result.status === 304) continue;
            if (result.status !== 200) {
                console.warn(LOG_PREFIX, `"${dataFile.file}" could not be downloaded (HTTP ${result.status}). The previous copy is kept.`);
                continue;
            }
            try {
                writeScriptValue(`data:${dataFile.id}`, JSON.parse(result.text));
                writeScriptValue(`dataEtag:${dataFile.id}`, result.etag);
                console.info(LOG_PREFIX, `"${dataFile.file}" updated. It is used from the next page.`);
            } catch (error) {
                console.error(LOG_PREFIX, `"${dataFile.file}" is not valid JSON.`, error);
                showToast(`Power Script Loader: "${dataFile.file}" in the ${channel.id} repository has an error (${error.message}). The previous list is still used.`, true);
            }
        }
    }

    // Downloads the script only if it changed, and saves it only if its @version is different from the saved copy.
    // The data files are checked at the same time.
    async function checkForUpdate() {
        if (!readKey()) return { state: 'error', status: NO_KEY_STATUS, message: describeError(NO_KEY_STATUS) };
        const cachedCode = readScriptValue('code', '');
        const cachedVersion = readScriptValue('version', '');
        const result = await downloadLatest(cachedCode ? readScriptValue('etag', '') : '');
        if (result.status === 200 || result.status === 304) await updateDataFiles(result.repo);

        if (result.status === 304 || (result.status === 200 && cachedCode && readVersion(result.text) === cachedVersion)) {
            if (result.etag) writeScriptValue('etag', result.etag);
            return { state: 'current', version: cachedVersion, channel: result.channel };
        }
        if (result.status === 200) {
            const version = readVersion(result.text);
            if (!version) {
                return { state: 'error', status: 200, message: `"${script.file}" in the ${result.channel} repository has no @version line.` };
            }
            writeScriptValue('code', result.text);
            writeScriptValue('version', version);
            writeScriptValue('etag', result.etag);
            return { state: 'updated', version, channel: result.channel, code: result.text };
        }
        return { state: 'error', status: result.status, message: describeError(result.status) };
    }

    // The Loader updates itself through Tampermonkey: the header has @updateURL / @downloadURL pointing at the public
    // repository that holds only this file (no key or private data in it), and Tampermonkey replaces the Loader when
    // the @version there is higher. Nothing has to be pasted by hand.
    const isNewerVersion = (candidate, current) => {
        const parse = value => String(value).split('.').map(part => Number(part) || 0);
        const next = parse(candidate);
        const now = parse(current);
        for (let index = 0; index < Math.max(next.length, now.length); index++) {
            const difference = (next[index] || 0) - (now[index] || 0);
            if (difference !== 0) return difference > 0;
        }
        return false;
    };

    // The script needs a newer Loader than this one: nothing starts until Tampermonkey has updated it.
    function blockUntilLoaderUpdated(minLoader) {
        if (!isTopFrame) return;
        const build = () => {
            if (document.getElementById('power-script-loader-block')) return;
            const overlay = document.createElement('div');
            overlay.id = 'power-script-loader-block';
            Object.assign(overlay.style, {
                position: 'fixed', inset: '0', zIndex: '2147483647', background: 'rgba(15,23,42,.92)', display: 'flex',
                alignItems: 'center', justifyContent: 'center', font: '15px/1.5 system-ui, -apple-system, Segoe UI, sans-serif'
            });
            const card = document.createElement('div');
            Object.assign(card.style, { maxWidth: '460px', padding: '24px', borderRadius: '12px', background: '#1f2937', color: '#fff', whiteSpace: 'pre-line' });
            card.textContent = `Power Script Loader update required.\nThis Loader is ${LOADER_VERSION}; the scripts need ${minLoader} or newer, so they were not started.\nTampermonkey updates the Loader by itself. To get it now: Tampermonkey icon > Dashboard > Utilities > Check for userscript updates, then reload this page.`;
            overlay.appendChild(card);
            document.body.appendChild(overlay);
        };
        if (document.body) build(); else document.addEventListener('DOMContentLoaded', build, { once: true });
    }

    // Checked when the page opens and then every hour while it stays open (only while the tab is visible), so a portal
    // left open for days still gets the new version. After a failed check it tries again in 15 minutes, not tomorrow.
    // Asking GitHub with the saved ETag costs nothing when the file did not change.
    const CHECK_EVERY_MS = 60 * 60 * 1000;
    const RETRY_AFTER_MS = 15 * 60 * 1000;
    const CHECK_TICK_MS = 5 * 60 * 1000;
    const ERROR_NOTICE_EVERY_MS = 6 * 60 * 60 * 1000;
    let reloadPromptedFor = '';

    // A newer copy is saved (by this tab or another one) than the one this page is running: offer to reload.
    function promptReloadIfNewer() {
        if (!started || !isTopFrame) return;
        const saved = readScriptValue('version', '');
        if (!saved || !runningVersion || saved === runningVersion || reloadPromptedFor === saved) return;
        reloadPromptedFor = saved;
        showToast(`${script.name} ${saved} is ready (this page runs ${runningVersion}).`, false, { label: 'Reload now', run: () => location.reload() });
    }

    async function scheduledCheck() {
        const last = Number(readScriptValue('lastCheckAt', 0)) || 0;
        const wait = readScriptValue('lastCheckFailed', false) ? RETRY_AFTER_MS : CHECK_EVERY_MS;
        if (Date.now() - last < wait) return;
        // Claimed before asking GitHub, so other tabs opened at the same moment do not check too.
        writeScriptValue('lastCheckAt', Date.now());
        if (addonsEnabled && readAddonsPassphrase()) {
            // The new add-ons version starts on the next page that opens. Errors are only logged.
            updateAddons().then(outcome => { if (outcome !== 'current' && outcome !== 'updated') console.warn(LOG_PREFIX, outcome); });
        }
        const result = await checkForUpdate();
        writeScriptValue('lastCheckFailed', result.state === 'error');
        if (result.state === 'updated') {
            writeScriptValue('updatedNotice', result.version);
            console.info(LOG_PREFIX, `${script.name} ${result.version} downloaded (${result.channel} channel). It starts on the next page.`);
        } else if (result.state === 'error') {
            console.warn(LOG_PREFIX, result.message);
            const lastNotice = Number(readScriptValue('lastErrorNoticeAt', 0)) || 0;
            if (result.status !== 0 && Date.now() - lastNotice > ERROR_NOTICE_EVERY_MS) {
                writeScriptValue('lastErrorNoticeAt', Date.now());
                showToast(`Power Script Loader: ${result.message}`, true);
            }
        }
        promptReloadIfNewer();
    }

    function startScheduledChecks() {
        scheduledCheck();
        setInterval(() => {
            if (document.visibilityState !== 'visible') return;
            scheduledCheck();
            promptReloadIfNewer();
        }, CHECK_TICK_MS);
    }

    // First time on this portal: there is no saved copy yet, so the script is downloaded and started now.
    async function firstInstall() {
        if (!readKey() && !askForKey()) {
            showToast(`Power Script Loader: ${describeError(NO_KEY_STATUS)}`, true);
            return;
        }
        await manualCheck();
    }

    // "Check for updates now" in the Tampermonkey menu, also used for the first install and after a new key.
    // ExpertApp: asks the running script to read the team's SharePoint lists again (the same as the Settings button
    // "Update lists now"). A plain event on the page: the script listens for it. Returns false if it is not running.
    function requestListsRefresh() {
        if (script.id !== 'expertapp' || !started) return false;
        document.dispatchEvent(new CustomEvent('expertapp-refresh-lists', { bubbles: true }));
        return true;
    }

    async function manualCheck() {
        // The lists are refreshed first, in parallel with the version check, so "Check for updates now" checks everything.
        const listsNote = requestListsRefresh() ? '\nThe SharePoint lists are being updated too.' : '';
        const result = await checkForUpdate();
        if (result.state === 'error') {
            showToast(`Power Script Loader: ${result.message}${listsNote}`, true);
            return;
        }
        writeScriptValue('lastCheckAt', Date.now());
        writeScriptValue('lastCheckFailed', false);
        writeScriptValue('updatedNotice', '');
        if (result.state === 'current') {
            showToast(`${script.name} is up to date (${result.version}, ${result.channel} channel).${listsNote}`);
        } else if (!started) {
            startScript(result.code, result.channel);
            showToast(`${script.name} ${result.version} installed (${result.channel} channel).`);
        } else {
            showToast(`${script.name} updated to ${result.version} (${result.channel} channel).\nReload the page to use it.${listsNote}`);
        }
        // Add-ons (managers): the encrypted file is checked at the same time.
        if (addonsEnabled && readAddonsPassphrase()) {
            const outcome = await updateAddons();
            if (outcome !== 'current' && outcome !== 'updated') console.warn(LOG_PREFIX, outcome);
        }
    }

    // ---------- Expert App Addons (managers only) ----------
    // The add-ons file sits in the same repository as the other scripts, but encrypted ("Expert App Addons.enc"),
    // so a colleague who can read the repository still cannot read or run it. Whoever has the add-ons code
    // (a passphrase, set once in the Tampermonkey menu) gets it decrypted here and run in the portal page.
    // To take someone out: change the passphrase, encrypt the file again, and tell the others the new code.
    // The format is written by "Encrypt-Addons.ps1": "PSENC1", then base64 of
    // salt(16) + iv(16) + AES-256-CBC ciphertext + HMAC-SHA256(salt + iv + ciphertext).
    const ADDONS = { file: 'Expert App Addons.enc', name: 'Expert App Addons', suffix: '-addons' };
    const ADDONS_MAGIC = 'PSENC1';
    const ADDONS_KDF_ITERATIONS = 200000;
    const readAddonsPassphrase = () => String(GM_getValue('addons:passphrase', '') || '');

    async function decryptAddons(text, passphrase) {
        const parts = String(text).trim().split(/\s+/);
        if (parts[0] !== ADDONS_MAGIC || !parts[1]) throw new Error('unknown file format');
        const bytes = Uint8Array.from(atob(parts.slice(1).join('')), character => character.charCodeAt(0));
        if (bytes.length < 16 + 16 + 16 + 32) throw new Error('file too short');
        const macStart = bytes.length - 32;
        const salt = bytes.slice(0, 16);
        const iv = bytes.slice(16, 32);
        const data = bytes.slice(32, macStart);
        const baseKey = await crypto.subtle.importKey('raw', new TextEncoder().encode(passphrase), 'PBKDF2', false, ['deriveBits']);
        const derived = new Uint8Array(await crypto.subtle.deriveBits(
            { name: 'PBKDF2', hash: 'SHA-256', salt, iterations: ADDONS_KDF_ITERATIONS }, baseKey, 512));
        const macKey = await crypto.subtle.importKey('raw', derived.slice(32), { name: 'HMAC', hash: 'SHA-256' }, false, ['verify']);
        if (!await crypto.subtle.verify('HMAC', macKey, bytes.slice(macStart), bytes.slice(0, macStart))) {
            throw new Error('wrong add-ons code');
        }
        const aesKey = await crypto.subtle.importKey('raw', derived.slice(0, 32), 'AES-CBC', false, ['decrypt']);
        return new TextDecoder('utf-8').decode(await crypto.subtle.decrypt({ name: 'AES-CBC', iv }, aesKey, data));
    }

    function forgetAddons() {
        GM_setValue('addons:passphrase', '');
        GM_setValue('addons:enc', '');
        GM_setValue('addons:etag', '');
    }

    // Decrypts the saved add-ons file and starts it at the moment its own @run-at asks for.
    let addonsStarted = false;
    async function startAddons() {
        const encrypted = GM_getValue('addons:enc', '');
        const passphrase = readAddonsPassphrase();
        if (addonsStarted || !encrypted || !passphrase) return false;
        let code;
        try {
            code = await decryptAddons(encrypted, passphrase);
        } catch (error) {
            // Wrong or old code (for example after the code was changed): stop quietly from now on.
            console.warn(LOG_PREFIX, `${ADDONS.name} could not be opened: ${error.message}`);
            forgetAddons();
            showToast(`${ADDONS.name} is not available for this add-ons code any more.\nUse the Tampermonkey menu: Power Script Loader → Set add-ons code, if you have the new one.`, true);
            return false;
        }
        if (!matchesPage(code)) return false;
        addonsStarted = true;
        const loaderInfo = Object.freeze({ loaderVersion: LOADER_VERSION, profile: PROFILE, channel: GM_getValue(CHANNEL_STORAGE, ''), version: readVersion(code) });
        const run = () => runInPage(code, loaderInfo, ADDONS);
        const runAt = readHeaderValues(code, 'run-at')[0] || 'document-end';
        if (runAt !== 'document-start' && document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', run, { once: true });
        } else {
            run();
        }
        return true;
    }

    // Downloads the encrypted file only if it changed. Returns 'updated', 'current' or an error message.
    async function updateAddons() {
        const hasCopy = Boolean(GM_getValue('addons:enc', ''));
        const result = await downloadLatest(hasCopy ? GM_getValue('addons:etag', '') : '', ADDONS.file);
        if (result.status === 304) return 'current';
        if (result.status === 200) {
            GM_setValue('addons:enc', result.text);
            GM_setValue('addons:etag', result.etag);
            return 'updated';
        }
        if (result.status === 404) return `"${ADDONS.file}" was not found in the repository.`;
        return describeError(result.status);
    }

    // After 5 wrong codes in a row the option is switched off for 4 hours. This only slows down guessing on
    // this computer; the real protection is the length of the code itself.
    const ADDONS_MAX_FAILURES = 5;
    const ADDONS_LOCK_MS = 4 * 60 * 60 * 1000;
    const addonsLockedUntil = () => Number(GM_getValue('addons:lockUntil', 0)) || 0;
    const addonsLocked = () => Date.now() < addonsLockedUntil();

    function registerWrongAddonsCode() {
        const failures = (Number(GM_getValue('addons:failures', 0)) || 0) + 1;
        if (failures >= ADDONS_MAX_FAILURES) {
            GM_setValue('addons:failures', 0);
            GM_setValue('addons:lockUntil', Date.now() + ADDONS_LOCK_MS);
            return `Too many wrong codes. The add-ons option is switched off for 4 hours.`;
        }
        GM_setValue('addons:failures', failures);
        return `This add-ons code is not correct (${ADDONS_MAX_FAILURES - failures} tries left).`;
    }

    async function setAddonsCode() {
        if (addonsLocked()) {
            showToast(`Power Script Loader: the add-ons option is switched off until ${new Date(addonsLockedUntil()).toLocaleTimeString()}.`, true);
            return;
        }
        const typed = (prompt('Power Script Loader\n\nPaste the add-ons code (only for managers):') || '').trim();
        if (!typed) return;
        if (!readKey()) {
            showToast(`Power Script Loader: ${describeError(NO_KEY_STATUS)}`, true);
            return;
        }
        const outcome = await updateAddons();
        const encrypted = GM_getValue('addons:enc', '');
        if (!encrypted) {
            showToast(`Power Script Loader: ${outcome}`, true);
            return;
        }
        try {
            await decryptAddons(encrypted, typed);
        } catch (error) {
            showToast(`Power Script Loader: ${registerWrongAddonsCode()}`, true);
            return;
        }
        GM_setValue('addons:failures', 0);
        GM_setValue('addons:passphrase', typed);
        addonsStarted = false;
        const started = await startAddons();
        showToast(started ? `${ADDONS.name} installed.` : `${ADDONS.name} saved. Reload the page to use it.`);
    }

    // The add-ons only exist on the ExpertApp portal, in the main page.
    const addonsEnabled = script.id === 'expertapp' && isTopFrame;
    if (addonsEnabled) startAddons();

    const cachedCode = readScriptValue('code', '');
    if (cachedCode) {
        // The saved copy starts straight away, without waiting for GitHub.
        startScript(cachedCode, GM_getValue(CHANNEL_STORAGE, ''));
        const notice = readScriptValue('updatedNotice', '');
        if (isTopFrame && started && notice) {
            writeScriptValue('updatedNotice', '');
            showToast(`${script.name} updated to ${notice}.`);
        }
        if (isTopFrame) startScheduledChecks();
    } else if (isTopFrame) {
        firstInstall();
    }

    if (isTopFrame) {
        GM_registerMenuCommand('Check for updates now', manualCheck);
        GM_registerMenuCommand('Set access key', () => {
            if (!askForKey()) return;
            GM_setValue(CHANNEL_STORAGE, '');
            manualCheck();
        });
        if (script.id === 'expertapp') {
            // While locked after wrong codes, the option is not even in the menu.
            if (!addonsLocked()) GM_registerMenuCommand('Set add-ons code (managers)', setAddonsCode);
            GM_registerMenuCommand('Remove add-ons', () => {
                forgetAddons();
                showToast(`${ADDONS.name} removed. Reload the page.`);
            });
        }
        GM_registerMenuCommand('Show channel and version', () => {
            showToast([
                `${script.name}: ${readScriptValue('version', '') || 'not installed'}`,
                `Channel: ${GM_getValue(CHANNEL_STORAGE, '') || 'unknown'}`,
                `Last check: ${Number(readScriptValue('lastCheckAt', 0)) ? new Date(Number(readScriptValue('lastCheckAt', 0))).toLocaleString() : 'never'}`,
                `Loader: ${LOADER_VERSION}`,
                ...(script.id === 'expertapp' ? [`Add-ons: ${readAddonsPassphrase() && GM_getValue('addons:enc', '') ? 'on' : 'off'}`] : [])
            ].join('\n'));
        });
    }
})();
