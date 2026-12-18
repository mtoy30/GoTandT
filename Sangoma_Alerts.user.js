// ==UserScript==
// @name         Sangoma_Alerts
// @namespace    gotandt-sangoma-offline-extension-alerts
// @version      1.2.1
// @updateURL    https://raw.githubusercontent.com/mtoy30/GoTandT/main/Sangoma_Alerts.user.js
// @downloadURL  https://raw.githubusercontent.com/mtoy30/GoTandT/main/Sangoma_Alerts.user.js
// @description  Show offline extensions from the selected Sangoma queue in Sangoma and GOat Dynamics.
// @match        https://gott.starcenter.star2star.com/panel/queue*
// @match        https://gotandt.crm.dynamics.com/*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @run-at       document-idle
// @noframes
// ==/UserScript==

(() => {
    'use strict';

    const isSangoma = location.hostname === 'gott.starcenter.star2star.com';
    if (isSangoma && !/^\/panel\/queue\/?$/.test(location.pathname)) return;

    const stateKey = 'sangomaQueueOfflineExtensions';
    const recipientKey = 'sangomaTeamsRecipient:';
    const heartbeatMs = 15_000;
    const staleAfterMs = 90_000;
    const freeTableSelector = 'table[ng-show*="agentGetters.freeAgents"]';
    const offlineSelector = '.deactivated-extension[uib-tooltip="Extension is offline."]';
    const rushSelector = '[title^="Drag to move RUSH Referrals"], [aria-label^="RUSH Referrals"]';
    const source = crypto.randomUUID();
    let shown = '';
    let collapsed = false;
    let rushButton;

    const host = document.createElement('div');
    host.id = 'gotandt-sangoma-offline-alerts';
    host.style.cssText = 'all:initial;position:fixed;z-index:2147483646;display:none;';
    const shadow = host.attachShadow({ mode: 'open' });
    shadow.innerHTML = `
        <style>
            :host { color-scheme: light; }
            * { box-sizing: border-box; }
            button, section { font: 600 13px/1.35 "Segoe UI", Arial, sans-serif; }
            button[aria-controls] {
                width: 176px; min-height: 34px; display: block; padding: 6px 9px;
                border: 0; border-radius: 6px; background: #9f291d; color: white;
                box-shadow: 0 2px 8px #0003; cursor: pointer;
            }
            button:focus-visible { outline: 2px solid #145dbf; outline-offset: 2px; }
            section {
                position: absolute; bottom: calc(100% + 8px); width: min(268px, calc(100vw - 24px));
                padding: 10px 12px; border: 1px solid #e4b9b4; border-radius: 8px;
                color: #3a211d; background: #fffaf9; box-shadow: 0 4px 18px #0003;
            }
            section.below { top: calc(100% + 8px); bottom: auto; }
            [hidden] { display: none; }
            p { margin: 0; }
            ul {
                margin: 6px 0 0; padding-left: 18px; overflow: auto;
                max-height: min(150px, 24vh); overflow-wrap: anywhere; font-weight: 400;
            }
            li + li { margin-top: 4px; }
            .notify {
                margin-left: 5px; padding: 1px 6px; cursor: pointer;
                border: 1px solid #c8c4e8; border-radius: 4px;
                color: #352575; background: #f0edff; font-size: 11px;
                vertical-align: baseline;
            }
        </style>
        <section id="details" role="status" aria-live="polite">
            <p>Sangoma · Free agents</p>
            <ul></ul>
        </section>
        <button type="button" aria-controls="details" aria-expanded="true">Offline extensions</button>
    `;
    const toggle = shadow.querySelector('button');
    const details = shadow.querySelector('section');
    const list = shadow.querySelector('ul');
    document.body.append(host);

    function visible(element) {
        return element && element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility === 'visible';
    }

    function readAgents() {
        if (location.hash !== '#details') return null;
        const tables = document.querySelectorAll(freeTableSelector);
        if (!tables.length) return null;
        const agents = new Map();

        for (const marker of document.querySelectorAll(`${freeTableSelector} ${offlineSelector}`)) {
            if (!visible(marker)) continue;
            const row = marker.closest('tr');
            const nameCell = row?.querySelector('.agent-name');
            const nameLink = nameCell?.querySelector('a[href]');
            const name = (nameLink || nameCell)?.textContent.trim();
            const extension = row?.querySelector('.agent-extension')?.textContent.trim().match(/^\d+/)?.[0];
            if (!name) continue;
            const agentId = nameLink?.getAttribute('href') || JSON.stringify([name, extension || '']);
            const id = JSON.stringify([agentId, extension || '']);
            agents.set(id, { agentId, name, extension: extension || '' });
        }

        return [...agents].sort(([left], [right]) => left.localeCompare(right))
            .map(([, agent]) => agent);
    }

    function findRushButton() {
        const candidates = [...document.querySelectorAll(rushSelector)];
        const matchingButton = candidates.find(visible);
        if (matchingButton) return matchingButton;

        return [...document.querySelectorAll('button, [role="button"]')].find(button =>
            /^RUSH Referrals\s*\(/i.test(button.textContent.trim()) && visible(button));
    }

    function positionAlert() {
        if (!shown) return;
        const gap = 10;
        const edge = 12;
        const width = document.documentElement.clientWidth;
        const height = window.innerHeight;
        const buttonWidth = toggle.offsetWidth;
        const buttonHeight = toggle.offsetHeight;
        const detailWidth = details.offsetWidth;
        let left = width - buttonWidth - 18;
        let top = height - buttonHeight - 18;

        if (!isSangoma) {
            if (!rushButton?.isConnected || !visible(rushButton)) rushButton = findRushButton();
            const anchor = rushButton?.getBoundingClientRect();
            if (anchor) {
                left = anchor.right + gap;
                top = anchor.top;
                if (left + buttonWidth + edge > width) {
                    left = anchor.left - buttonWidth - gap;
                    if (left < edge) {
                        left = width - buttonWidth - edge;
                        top = anchor.top - buttonHeight - gap;
                    }
                }
            }
        }

        left = Math.max(edge, Math.min(left, width - buttonWidth - edge));
        top = Math.max(edge, Math.min(top, height - buttonHeight - edge));
        host.style.left = `${left}px`;
        host.style.top = `${top}px`;
        details.style.left = `${Math.min(0, width - left - detailWidth - edge)}px`;
        details.classList.toggle('below', top < details.offsetHeight + edge + 8);
    }

    function setCollapsed(value) {
        collapsed = value;
        details.hidden = value;
        toggle.setAttribute('aria-expanded', String(!value));
        positionAlert();
    }

    function notifyInTeams(agent, editRecipient = false) {
        const key = recipientKey + (agent.agentId || JSON.stringify([agent.name, agent.extension]));
        let recipient = GM_getValue(key, '');

        if (editRecipient || !recipient) {
            const address = window.prompt(`Enter the Microsoft Teams work email or sign-in address for ${agent.name}.`, recipient);
            if (address === null) return;
            recipient = address.trim();

            if (!/^[a-z0-9.!_+%-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/i.test(recipient)) {
                window.alert('Enter one valid Microsoft Teams work email or sign-in address.');
                return;
            }

            GM_setValue(key, recipient);
            if (editRecipient) return;
            if (navigator.userActivation?.isActive === false) {
                window.alert('Teams address saved. Click Notify again to open Teams.');
                return;
            }
        }

        const extension = agent.extension ? ` ${agent.extension}` : '.';
        const message = `Hi, Sangoma is showing you closed the tab while logged into your extension${extension} Please reopen the phone tab Thanks!`;
        const url = `msteams://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(recipient)}&message=${encodeURIComponent(message)}`;
        window.location.assign(url);
    }

    function render(snapshot) {
        const agents = snapshot && Date.now() - snapshot.checkedAt < staleAfterMs
            ? snapshot.agents : [];
        const next = agents.length ? JSON.stringify(agents) : '';
        if (next === shown) return;
        shown = next;
        host.style.display = shown ? 'block' : 'none';
        if (!shown) return;

        const items = agents.map(agent => {
            const { name, extension } = agent;
            const item = document.createElement('li');
            item.textContent = extension ? `${name} · Ext. ${extension}` : name;

            const notify = document.createElement('button');
            notify.type = 'button';
            notify.className = 'notify';
            notify.textContent = 'Notify';
            notify.title = 'Open a Teams draft. Shift-click or right-click to edit the recipient.';
            notify.setAttribute('aria-label', `Notify ${name} in Teams. Shift-click to edit the recipient.`);
            notify.addEventListener('click', event => notifyInTeams(agent, event.shiftKey));
            notify.addEventListener('contextmenu', event => {
                event.preventDefault();
                notifyInTeams(agent, true);
            });
            item.append(' ', notify);
            return item;
        });
        list.replaceChildren(...items);
        toggle.textContent = `Offline extensions (${agents.length})`;
        setCollapsed(false);
    }

    toggle.addEventListener('click', () => setCollapsed(!collapsed));
    window.addEventListener('resize', positionAlert);
    GM_addValueChangeListener(stateKey, (_key, _old, snapshot) => render(snapshot));
    render(GM_getValue(stateKey, null));

    function refreshAlert() {
        render(GM_getValue(stateKey, null));
        positionAlert();
    }

    document.addEventListener('visibilitychange', refreshAlert);
    window.addEventListener('pageshow', refreshAlert);
    window.setInterval(refreshAlert, 1_000);

    if (!isSangoma) return;

    let scanTimer;
    let selectionPending = false;
    function publishAgents() {
        const previous = GM_getValue(stateKey, null);
        const now = Date.now();
        const ownsSnapshot = previous?.source === source;
        const hasFreshSource = previous && now - previous.checkedAt < staleAfterMs;
        if (!selectionPending && !ownsSnapshot && hasFreshSource) return;

        const agents = readAgents();
        if (!agents) {
            if (ownsSnapshot) {
                GM_setValue(stateKey, null);
                render(null);
            }
            return;
        }

        selectionPending = false;
        const queueView = location.search;
        const changed = !ownsSnapshot || previous.queueView !== queueView ||
            JSON.stringify(agents) !== JSON.stringify(previous.agents);
        if (!changed && now - previous.checkedAt < heartbeatMs) return;

        const snapshot = { agents, queueView, checkedAt: now, source };
        GM_setValue(stateKey, snapshot);
        render(snapshot);
    }

    function selectCurrentQueue() {
        selectionPending = document.visibilityState === 'visible' && location.hash === '#details';
        publishAgents();
    }

    function scheduleScan() {
        if (scanTimer) return;
        scanTimer = window.setTimeout(() => {
            scanTimer = undefined;
            publishAgents();
        }, 150);
    }

    const observer = new MutationObserver(scheduleScan);
    observer.observe(document.body, {
        childList: true,
        subtree: true,
        attributes: true,
        attributeFilter: ['class', 'hidden', 'uib-tooltip'],
    });
    document.addEventListener('visibilitychange', selectCurrentQueue);
    window.addEventListener('focus', selectCurrentQueue);
    window.addEventListener('hashchange', selectCurrentQueue);
    window.addEventListener('popstate', selectCurrentQueue);
    window.addEventListener('pageshow', selectCurrentQueue);
    window.setInterval(publishAgents, heartbeatMs);
    selectCurrentQueue();
})();
