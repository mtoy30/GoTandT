// ==UserScript==
// @name         Dispatch Helper - Open CRM Referral
// @namespace    gotandt-dispatch-helper
// @version      1.3.0
// @updateURL    https://raw.githubusercontent.com/mtoy30/GoTandT/main/Dispatch%20Helper%20-%20Open%20CRM%20Referral.user.js
// @downloadURL  https://raw.githubusercontent.com/mtoy30/GoTandT/main/Dispatch%20Helper%20-%20Open%20CRM%20Referral.user.js
// @description  Opens the referral, commits the Stop 1 pickup time, and logs the availability email on the matching GOat provider.
// @match        https://gotandt.crm.dynamics.com/main.aspx*
// @match        https://runtime-app.powerplatform.com/publishedapp/*
// @run-at       document-start
// @grant        none
// ==/UserScript==

(() => {
    "use strict";

    const origin = "https://gotandt.crm.dynamics.com";
    const runtime = "https://runtime-app.powerplatform.com";
    const player = "https://apps.powerapps.com";
    const providerApp = "a8d1432f-a7df-4bc7-adea-17d0f40eae98";
    const appointmentApp = "64b5e8da-cfa4-45eb-b45f-f03bf841fdc6";
    const channel = "dispatch-helper-provider-v1";
    if (location.origin === runtime) { connectPowerAppsFrame(); return; }
    if (window !== top || location.origin !== origin) return;

    const launch = new URLSearchParams(location.hash.slice(1));
    const prefix = "#dispatch-referral=";
    const referral = launch.get("dispatch-referral") || "";
    const request = launch.get("request") || "";
    const reuseTab = launch.get("reuse-tab") === "1";
    if (referral && !/^[0-9]+(?:-[A-Za-z0-9]+){1,5}$/.test(referral)) return;
    if (request && (!referral || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(request))) return;
    if (referral) history.replaceState(history.state, "", location.pathname + location.search);
    const providerJob = request ? readProviderJob() : Promise.resolve(null);

    const appId = "124c82b7-928d-ed11-81ac-000d3a341b5a";
    const tableName = "gtt_referral";
    const routing = new BroadcastChannel("dispatch-helper-bulk-tabs-v1");
    const tabId = crypto.randomUUID();
    const handled = new Set();
    let providerUpdateActive = false;
    if (!referral) routing.addEventListener("message", receiveTabRequest);
    const tableMetadata = "EntityDefinitions(LogicalName='" + tableName + "')";
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 20000);

    async function readJson(path) {
        const response = await fetch("/api/data/v9.2/" + path, {
            credentials: "same-origin",
            headers: { Accept: "application/json" },
            signal: controller.signal
        });
        if (!response.ok) {
            if (response.status === 401 || response.status === 403) {
                throw new Error("Sign in to GOat with an account that can read referrals.");
            }
            throw new Error("Dynamics lookup returned HTTP " + response.status + ".");
        }
        if (!response.headers.get("content-type")?.includes("application/json")) {
            throw new Error("Sign in to GOat in this Edge profile, then retry.");
        }
        return response.json();
    }

    function isLogicalName(value) {
        return typeof value === "string" && /^[a-z][a-z0-9_]*$/i.test(value);
    }

    async function findRows(entitySet, idField, fields) {
        const filter = fields.map(field => field + " eq '" + referral + "'").join(" or ");
        const query = "?$select=" + [idField, ...fields].join(",") +
            "&$top=2&$filter=" + encodeURIComponent(filter);
        const result = await readJson(entitySet + query);
        if (!Array.isArray(result.value)) throw new Error("Dynamics returned an unexpected lookup result.");
        return result.value.filter(row => fields.some(field =>
            typeof row[field] === "string" && row[field].toLowerCase() === referral.toLowerCase()
        ));
    }

    function isReferralNumberColumn(attribute) {
        const label = attribute.DisplayName?.UserLocalizedLabel?.Label ??
            attribute.DisplayName?.LocalizedLabels?.find(item => item.LanguageCode === 1033)?.Label ?? "";
        return /^(?:referral\s*(?:number|no\.?|#)|referral)$/i.test(label.trim()) ||
            /(?:^|_)referral_?(?:number|no|num)$/i.test(attribute.LogicalName);
    }

    async function openReferral() {
        const metadata = await readJson(tableMetadata + "?$select=EntitySetName,PrimaryIdAttribute,PrimaryNameAttribute");
        const { EntitySetName: entitySet, PrimaryIdAttribute: idField, PrimaryNameAttribute: nameField } = metadata;
        if (![entitySet, idField, nameField].every(isLogicalName)) {
            throw new Error("Dynamics did not return the referral table metadata.");
        }

        let rows = await findRows(entitySet, idField, [nameField]);
        if (rows.length === 0) {
            const attributes = await readJson(tableMetadata +
                "/Attributes/Microsoft.Dynamics.CRM.StringAttributeMetadata?$select=LogicalName,DisplayName,IsValidForRead");
            if (!Array.isArray(attributes.value)) throw new Error("Dynamics did not return the referral columns.");
            const fields = [...new Set(attributes.value.filter(attribute =>
                attribute.IsValidForRead && isLogicalName(attribute.LogicalName) &&
                attribute.LogicalName !== nameField && isReferralNumberColumn(attribute)
            ).map(attribute => attribute.LogicalName))];
            if (fields.length > 0) rows = await findRows(entitySet, idField, fields);
        }

        if (rows.length === 0) throw new Error("Dynamics did not find an exact referral number match.");
        if (rows.length > 1) throw new Error("Dynamics returned more than one exact match.");
        const id = rows[0][idField];
        if (typeof id !== "string" || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(id)) {
            throw new Error("Dynamics did not return a valid referral record ID.");
        }
        const record = new URL("/main.aspx", location.origin);
        record.search = new URLSearchParams({ appid: appId, pagetype: "entityrecord", etn: tableName, id });
        const job = await providerJob;
        const navigate = () => {
            if (job) sessionStorage.setItem(channel, JSON.stringify({ ...job, id, expires: Date.now() + 180000 }));
            location.replace(record.href);
        };
        if (!reuseTab) {
            navigate();
            return;
        }

        const result = await routeToOpenTab(id, job);
        if (result === "accepted") {
            window.close();
            if (!window.closed) message("Referral " + referral + " is open in another Edge tab. You can close this tab.");
        } else if (result === "unconfirmed") {
            message("Check the open tab for referral " + referral + " to confirm whether the provider update started.");
        } else if (job) {
            message("No ready Edge tab matched referral " + referral + ".", [
                [job.unavailable ? "Open referral" : "Open and update", navigate],
                ["Dismiss", () => {}]
            ]);
        } else {
            navigate();
        }
    }

    function matchesOpenTab(id, number) {
        const url = new URL(location.href);
        const titleTokens = document.title.toLowerCase().match(/[a-z0-9]+(?:-[a-z0-9]+)*/g) || [];
        return url.searchParams.get("pagetype") === "entityrecord" &&
            url.searchParams.get("etn") === tableName &&
            normalize(url.searchParams.get("id")) === normalize(id) &&
            titleTokens.includes(number.toLowerCase());
    }

    function receiveTabRequest(event) {
        const data = event.data;
        if (!data || !["probe", "deliver"].includes(data.type) ||
            typeof data.number !== "string" || !matchesOpenTab(data.id, data.number)) return;
        if (data.type === "probe") {
            if (!data.wantsUpdate || !providerUpdateActive) {
                routing.postMessage({ type: "offer", token: data.token, tabId });
            }
            return;
        }
        if (data.tabId !== tabId || handled.has(data.token) || (data.job && providerUpdateActive)) return;
        if (data.job && data.job.referral !== data.number) return;
        handled.add(data.token);
        routing.postMessage({ type: "accepted", token: data.token, tabId });
        window.focus();
        if (data.job) {
            runProviderUpdate({ ...data.job, id: data.id, expires: Date.now() + 180000 });
        }
    }

    function routeToOpenTab(id, job) {
        return new Promise(resolve => {
            const token = request || crypto.randomUUID();
            let target;
            let probeTimer;
            let deadline;
            function finish(result) {
                clearInterval(probeTimer);
                clearTimeout(deadline);
                routing.removeEventListener("message", receive);
                resolve(result);
            }
            function receive(event) {
                const reply = event.data;
                if (!reply || reply.token !== token) return;
                if (reply.type === "offer" && !target && typeof reply.tabId === "string") {
                    target = reply.tabId;
                    clearInterval(probeTimer);
                    clearTimeout(deadline);
                    deadline = setTimeout(() => finish("unconfirmed"), 6500);
                    routing.postMessage({ type: "deliver", token, tabId: target, id, number: referral, job });
                } else if (reply.type === "accepted" && target && reply.tabId === target) {
                    finish("accepted");
                }
            }
            function probe() {
                routing.postMessage({ type: "probe", token, id, number: referral, wantsUpdate: Boolean(job) });
            }
            routing.addEventListener("message", receive);
            deadline = setTimeout(() => finish("no-match"), 4500);
            probeTimer = setInterval(probe, 400);
            probe();
        });
    }

    function showFailure(error) {
        const detail = error.name === "AbortError" ? "The Dynamics lookup timed out." : error.message;
        const show = () => {
            const banner = document.createElement("aside");
            banner.setAttribute("role", "alert");
            banner.style.cssText = "position:fixed;right:20px;bottom:20px;z-index:2147483647;" +
                "max-width:380px;padding:14px 18px;border:1px solid #854d0e;background:#fffbeb;" +
                "color:#422006;font:14px/1.4 system-ui,sans-serif;box-shadow:0 4px 16px #0003";
            const message = document.createElement("div");
            message.textContent = "Could not open referral " + referral + ". " + detail;
            const retry = document.createElement("button");
            retry.type = "button";
            retry.textContent = "Retry";
            retry.addEventListener("click", () => {
                const address = new URL(location.href);
                address.hash = prefix + referral + (request ? "&request=" + request : "") +
                    (reuseTab ? "&reuse-tab=1" : "");
                history.replaceState(history.state, "", address);
                location.reload();
            });
            const dismiss = document.createElement("button");
            dismiss.type = "button";
            dismiss.textContent = "Dismiss";
            dismiss.addEventListener("click", () => banner.remove());
            banner.append(message, retry, dismiss);
            document.body.append(banner);
        };
        if (document.body) show();
        else document.addEventListener("DOMContentLoaded", show, { once: true });
    }

    function message(text, actions = [["Dismiss", () => {}]]) {
        const render = () => {
            document.getElementById(channel)?.remove();
            const banner = document.createElement("aside");
            banner.id = channel;
            banner.setAttribute("role", "alert");
            banner.style.cssText = "position:fixed;right:20px;bottom:20px;z-index:2147483647;" +
                "max-width:380px;padding:14px 18px;border:1px solid #234b70;background:#eef6ff;" +
                "color:#162c40;font:14px/1.4 system-ui,sans-serif;box-shadow:0 4px 16px #0003";
            banner.append(document.createTextNode(text));
            for (const [label, action] of actions) {
                const control = document.createElement("button");
                control.type = "button";
                control.textContent = label;
                control.style.margin = "8px 8px 0 0";
                control.addEventListener("click", () => { banner.remove(); action(); });
                banner.append(control);
            }
            document.body.append(banner);
        };
        if (document.body) render();
        else document.addEventListener("DOMContentLoaded", render, { once: true });
    }

    function normalize(value) {
        return (value || "").trim().replace(/\s+/g, " ").toLowerCase();
    }

    async function until(read, milliseconds = 18000) {
        const end = Date.now() + milliseconds;
        do {
            const value = read();
            if (value) return value;
            await new Promise(resolve => setTimeout(resolve, 125));
        } while (Date.now() < end);
        return null;
    }

    function one(items) { return items.length === 1 ? items[0] : null; }

    function visible(selector, root = document) {
        return Array.from(root.querySelectorAll(selector)).filter(el =>
            el.getClientRects().length && getComputedStyle(el).visibility === "visible");
    }

    function enabled(el) { return !el.disabled && el.getAttribute("aria-disabled") !== "true"; }

    async function readProviderJob() {
        async function read() {
            const raw = await navigator.clipboard.readText();
            const [signature, token, number, provider, pickupTimeOrEmail, ...lines] = raw.replace(/\r\n/g, "\n").split("\n");
            const note = lines.join("\n");
            if (token !== request || number !== referral) return null;
            const v2 = signature === "DispatchHelper provider update v2";
            if (v2) {
                if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(pickupTimeOrEmail || "")) return null;
            } else if (signature !== "DispatchHelper provider update v1" || !provider?.trim() || !note.trim()) {
                return null;
            }
            try {
                if (note.trim() && await navigator.clipboard.readText() === raw) await navigator.clipboard.writeText(note);
            } catch {
                // The handoff was already read. Restoring the previous clipboard text is optional.
            }
            return { referral, provider, note, pickupTime: v2 ? pickupTimeOrEmail : null };
        }
        try {
            await until(() => document.hasFocus(), 2500);
            const job = await read();
            if (job) return job;
        } catch {
            // A background tab or clipboard permission can require a click in Edge.
        }
        return new Promise(resolve => message("The provider note needs to be read from Excel’s clipboard.", [
            ["Read note and continue", async () => {
                let job;
                try { job = await read(); } catch { /* open the record and report the unsaved step */ }
                resolve(job || { referral, unavailable: true });
            }],
            ["Open referral only", () => resolve({ referral, unavailable: true })]
        ]));
    }

    function stripPaymentSuffix(value) {
        return value.trim().replace(/\s+\((?:ach|eft)\)$/i, "");
    }

    function byButton(label) {
        return one(visible("button,[role=button]").filter(el => enabled(el) &&
            [el.textContent, el.getAttribute("aria-label"), el.title].some(value => normalize(value) === label)));
    }

    function setField(field, value) {
        const prototype = field.tagName === "TEXTAREA" ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
        field.focus({ preventScroll: true });
        Object.getOwnPropertyDescriptor(prototype, "value").set.call(field, value);
        field.dispatchEvent(new Event("input", { bubbles: true }));
        field.dispatchEvent(new Event("change", { bubbles: true }));
        field.blur();
    }

    function providerDetails(name) {
        const expectedName = normalize(stripPaymentSuffix(name));
        const row = visible(".appmagic-label-text")
            .filter(label => normalize(stripPaymentSuffix(label.textContent)) === expectedName)
            .map(label => label.closest('[role="listitem"],li'))
            .find(Boolean);
        if (!row) return null;
        const candidates = visible("[title],[aria-label]", row).filter(el =>
            [el.title, el.getAttribute("aria-label")].some(value => /^more info(?:\.{3}|…)?$/i.test((value || "").trim())));
        return one([...new Set(candidates.map(el => el.closest("button,[role=button]") || el))].filter(enabled));
    }

    function statusControl() {
        return one(visible('[data-control-name="Contact Status_DataCard1"] [role="button"][aria-haspopup], ' +
            '[role="button"][title="Contact Status"]').filter(enabled));
    }

    function sentEmailSelected() {
        const control = statusControl();
        return control && [control.textContent, control.getAttribute("aria-label")].some(value =>
            normalize(value).replace(/^selected:\s*/, "") === "sent email");
    }

    function noteField() {
        return one(visible('[data-control-name="NoteText"] textarea, textarea[aria-label="Enter Notes"], ' +
            'textarea[placeholder="Enter Notes"]').filter(el => enabled(el) && !el.readOnly));
    }

    function providerSearchControls() {
        const input = one(visible('input[aria-label="Leave blank for all providers"], ' +
            'input[placeholder="Leave blank for all providers"]').filter(el => enabled(el) && !el.readOnly));
        const button = byButton("search");
        if (!input || !button || document.readyState !== "complete") return null;

        // Legs and Provider Type can render before Power Apps supplies their selections.
        const filters = visible('[id^="react-combobox-view-"][aria-label]').filter(el =>
            enabled(el) && /^selected:\s*(?!0(?:\s|$))\S/i.test(el.getAttribute("aria-label").trim()));
        if (filters.length < 2) return null;
        const busy = visible('[aria-busy="true"],[role="progressbar"]').some(el =>
            el === document.body || el.contains(input) || el.contains(button) ||
            /\b(?:loading|please wait)\b/i.test(el.getAttribute("aria-label") || el.textContent));
        return busy ? null : { input, button, filters };
    }

    async function waitForProviderSearch(isCurrent, timeout, settleTime) {
        let previous, readySince;
        return until(() => {
            if (!isCurrent()) throw Error("The referral changed during the provider update.");
            const search = providerSearchControls();
            const fingerprint = search?.filters.map(filter => filter.getAttribute("aria-label")).join("|");
            if (!search || search.input !== previous?.input || search.button !== previous?.button ||
                fingerprint !== previous?.fingerprint) readySince = Date.now();
            previous = search && { ...search, fingerprint };
            if (search && Date.now() - readySince >= settleTime) return search;
            return null;
        }, timeout);
    }

    function hasSearchInitializationError() {
        return /json parsing error,\s*expected ['"]object['"] but got ['"]undefined['"]/i
            .test(document.body?.innerText || "");
    }

    function nationalCheckbox() {
        return one(visible('input[type="checkbox"], [role="checkbox"]').filter(checkbox => {
            const labelledBy = (checkbox.getAttribute("aria-labelledby") || "").trim().split(/\s+/)
                .filter(Boolean).map(id => document.getElementById(id)?.textContent).join(" ");
            return enabled(checkbox) && [checkbox.getAttribute("aria-label"), labelledBy, checkbox.title,
                checkbox.textContent, ...Array.from(checkbox.labels || [], label => label.textContent)]
                .some(label => normalize(label) === "national");
        }));
    }

    function nationalIsChecked(checkbox) {
        return checkbox?.type === "checkbox" ? checkbox.checked : checkbox?.getAttribute("aria-checked") === "true";
    }

    async function searchForProvider(name, isCurrent) {
        const searchName = stripPaymentSuffix(name);
        const needsNational = /^anchored transport & translation(?: \([a-z]{2}\))?$/.test(normalize(searchName));
        for (let attempt = 0; attempt < 2; attempt++) {
            const search = await waitForProviderSearch(isCurrent, attempt ? 12000 : 35000, attempt ? 5000 : 4000);
            if (!search) throw Error("The Service Provider page did not finish loading. Search for the provider manually.");
            if (needsNational) {
                const checkbox = await until(nationalCheckbox, 3000);
                if (!checkbox || !isCurrent()) throw Error("The National checkbox was unavailable.");
                if (!nationalIsChecked(checkbox)) {
                    checkbox.click();
                    if (!await until(() => nationalIsChecked(nationalCheckbox()) && providerSearchControls(), 5000)) {
                        throw Error("The National checkbox could not be selected.");
                    }
                }
            }
            const controls = providerSearchControls();
            if (!controls || !isCurrent()) throw Error("Provider Search was unavailable.");
            setField(controls.input, searchName);

            // Give Power Apps time to process the Provider Name input and its blur event.
            await new Promise(resolve => setTimeout(resolve, 500));
            const committed = providerSearchControls();
            if (!isCurrent() || !committed || normalize(committed.input.value) !== normalize(searchName)) {
                throw Error("Provider Name could not be verified before searching.");
            }
            if (needsNational && !nationalIsChecked(nationalCheckbox())) {
                throw Error("The National checkbox was cleared before searching.");
            }
            committed.button.click();
            const result = await until(() => {
                if (!isCurrent()) throw Error("The referral changed during the provider update.");
                const details = providerDetails(name);
                if (details) return { details };
                if (!attempt && hasSearchInitializationError()) return { initializationError: true };
                return null;
            }, attempt ? 22000 : 25000);
            if (result?.details) return result.details;
            if (attempt && hasSearchInitializationError()) {
                throw Error("Power Apps returned a loading error after retrying Search. Search for the provider manually.");
            }
            if (!result?.initializationError) return null;
        }
    }

    async function saveProviderNote(job, isCurrent) {
        const details = await searchForProvider(job.provider, isCurrent);
        if (!details || !isCurrent()) throw Error("More Info was unavailable for the first matching provider.");
        details.click();

        const status = await until(statusControl);
        if (!status || !isCurrent()) throw Error("Contact Status was unavailable.");
        if (!sentEmailSelected()) {
            if (status.getAttribute("aria-expanded") !== "true") (status.querySelector(".combobox-view-chevron") || status).click();
            const option = await until(() => one(visible('[role="option"]').filter(el =>
                enabled(el) && normalize(el.textContent) === "sent email")), 6000);
            if (!option || !isCurrent()) throw Error("The Sent email option was unavailable.");
            option.click();
            if (!await until(sentEmailSelected, 5000)) throw Error("Sent email was not selected.");
        }
        const note = await until(noteField, 5000);
        if (!note || note.value.trim() || !isCurrent()) throw Error("Enter Notes was unavailable or already contained text.");
        setField(note, job.note);
        const save = await until(() => byButton("update status & add note"), 5000);
        const lines = value => value?.replace(/\r\n?/g, "\n");
        if (!save || !isCurrent() || !sentEmailSelected() ||
            lines(noteField()?.value) !== lines(job.note)) throw Error("The provider, status or note could not be verified before saving.");
        const matchingNotes = () => visible(".appmagic-label-text").filter(el =>
            normalize(el.textContent) === normalize(job.note)).length;
        const previousCount = matchingNotes();
        save.click();
        const confirmed = await until(() => matchingNotes() > previousCount, 12000);
        return confirmed ? "Saved Sent email and the availability note." :
            "Clicked Update Status & Add Note. Check the provider history to confirm it saved.";
    }

    function clockMinutes(value) {
        const match = /^(\d{1,2}):([0-5]\d)(?:\s*([ap]m))?$/i.exec((value || "").trim());
        if (!match) return null;
        const hour = Number(match[1]);
        const period = match[3]?.toLowerCase();
        if (period && (hour < 1 || hour > 12) || !period && hour > 23) return null;
        return (period ? hour % 12 + (period === "pm" ? 12 : 0) : hour) * 60 + Number(match[2]);
    }

    function pickupRow() {
        const gallery = one(visible('[data-control-name="Routing"]'));
        if (!gallery) return null;
        return one(visible('[role="listitem"],li', gallery).filter(row => {
            const labels = visible(".appmagic-label-text", row).map(label => normalize(label.textContent));
            return labels.includes("1") && labels.includes("pickup");
        }));
    }

    function pickupTypeControl(row) {
        if (!row) return null;
        const label = one(visible(".appmagic-dropdownLabelText", row).filter(el =>
            ["calculated", "time", "will call", "wait time"].includes(normalize(el.textContent))));
        const button = label?.closest('button,[role="button"]');
        return button && enabled(button) ? { label, button } : null;
    }

    function pickupTimeField(row, control) {
        if (!row || !control) return null;
        const typePosition = control.label.getBoundingClientRect();
        return one(visible('input[aria-label="hh:mm am" i], input[placeholder="hh:mm am" i], input[type="time"]', row)
            .filter(input => enabled(input) && !input.readOnly && input.getBoundingClientRect().left > typePosition.right));
    }

    function appointmentIcon(selector) {
        return one(visible(selector).filter(el => enabled(el) && getComputedStyle(el).cursor === "pointer"));
    }

    async function commitPickupTime(job, isCurrent) {
        const expected = clockMinutes(job.pickupTime);
        if (expected === null) throw Error("Excel did not provide a valid pickup time.");
        const save = () => appointmentIcon('[data-control-name="btnsave"] [data-control-part="icon"][title="Commit Routing Changes"]');
        const refresh = () => appointmentIcon('[data-control-name="RefreshGrid"] [data-control-part="icon"]');
        const check = read => () => {
            if (!isCurrent()) throw Error("The referral changed during the pickup update.");
            return read();
        };
        const control = await until(check(() => save() && refresh() && pickupTypeControl(pickupRow())), 35000);
        if (!control) throw Error("The Stop 1 pickup type or Commit Routing Changes button was unavailable.");

        if (normalize(control.label.textContent) !== "time") {
            control.button.click();
            const option = await until(check(() => one(visible('[role="option"][id^="appmagic-dropdownFlyout"]').filter(el =>
                enabled(el) && normalize(el.textContent) === "time"))), 5500);
            if (!option) throw Error("The Time choice was unavailable for Stop 1.");
            option.click();
        }

        const timeField = () => {
            const row = pickupRow();
            const currentType = pickupTypeControl(row);
            return normalize(currentType?.label.textContent) === "time" && pickupTimeField(row, currentType);
        };
        const field = await until(check(timeField), 6500);
        if (!field) throw Error("The Stop 1 P/U Time input was unavailable.");
        if (clockMinutes(field.value) !== expected) {
            const formatted = field.type === "time" ? job.pickupTime :
                (Math.floor(expected / 60) % 12 || 12) + ":" + String(expected % 60).padStart(2, "0") +
                (expected < 720 ? " AM" : " PM");
            setField(field, formatted);
        }
        await new Promise(resolve => setTimeout(resolve, 450));
        const commit = save();
        if (!isCurrent() || !commit || clockMinutes(timeField()?.value) !== expected) {
            throw Error("Stop 1 did not retain the exact pickup time before saving.");
        }
        commit.click();

        // Let the canvas app finish processing before reading the saved routing grid.
        await new Promise(resolve => setTimeout(resolve, 2400));
        const validation = visible('[data-control-name="bValidationError"]');
        if (validation.length) throw Error("Appointment Setup reported a routing validation error.");
        const reload = await until(check(refresh), 8000);
        if (!reload) throw Error("Commit Routing Changes was clicked. The routing grid could not be refreshed.");
        reload.click();

        await new Promise(resolve => setTimeout(resolve, 1000));
        if (!await until(check(() => clockMinutes(timeField()?.value) === expected), 12000)) {
            throw Error("Stop 1 did not show the same pickup time after refreshing the routing grid.");
        }
        return "Committed the Stop 1 pickup time.";
    }

    function connectPowerAppsFrame() {
        let properties;
        try { properties = JSON.parse(decodeURIComponent(location.hash.slice(1))); } catch { return; }
        const app = properties.appId;
        if (![providerApp, appointmentApp].includes(app) || properties.hostOrigin !== player || window === top) return;
        let active;
        function announce() { top.postMessage({ channel, app, type: "ready" }, origin); }
        let ready = setInterval(announce, 400);
        setTimeout(() => clearInterval(ready), 150000);
        window.addEventListener("message", async event => {
            const data = event.data;
            if (event.origin !== origin || event.source !== top || data?.channel !== channel || data.app !== app) return;
            if (data.type === "cancel") {
                if (active?.id === data.id) active = null;
                return;
            }
            if (data.type !== "update" || active) return;
            const operation = { id: data.id };
            active = operation;
            clearInterval(ready);
            const result = { channel, app, id: data.id, type: "result" };
            const isCurrent = () => active === operation;
            try {
                result.message = app === appointmentApp ? await commitPickupTime(data.job, isCurrent) :
                    await saveProviderNote(data.job, isCurrent);
            } catch (error) {
                result.message = error.message;
                result.failed = true;
            }
            if (isCurrent()) {
                active = null;
                top.postMessage(result, origin);
            }
            // A later batch can reuse the same embedded frame.
            clearInterval(ready);
            ready = setInterval(announce, 400);
            const windowTimer = ready;
            setTimeout(() => clearInterval(windowTimer), 150000);
        });
    }

    function belongsTo(source, frame) {
        try {
            for (let current = source; current && current !== window; current = current.parent) {
                if (current === frame.contentWindow) return true;
            }
        } catch { return false; }
        return false;
    }

    async function runPowerAppsStep(app, title, job, current, timeoutMs) {
        const tab = await until(() => one(visible('[role="tab"]').filter(el =>
            [el.textContent, el.getAttribute("aria-label"), el.title].some(value => normalize(value) === normalize(title)))), 35000);
        if (!tab || !current()) throw Error("The " + title + " tab was unavailable.");
        if (tab.getAttribute("aria-selected") !== "true") tab.click();

        return new Promise(resolve => {
            const id = crypto.randomUUID();
            let worker;
            const isCurrent = () => current() && tab.getAttribute("aria-selected") === "true";
            function finish(result) {
                clearTimeout(timer);
                clearInterval(watch);
                window.removeEventListener("message", receive);
                worker?.postMessage({ channel, app, id, type: "cancel" }, runtime);
                resolve(result);
            }
            function receive(event) {
                const data = event.data;
                if (event.origin !== runtime || data?.channel !== channel || data.app !== app || !isCurrent()) return;
                if (worker && event.source === worker && data.type === "result" && data.id === id) {
                    finish(data);
                } else if (!worker && data.type === "ready") {
                    const frame = one(visible("iframe").filter(el => {
                        try {
                            const url = new URL(el.src);
                            return url.origin === player && url.pathname.toLowerCase().endsWith("/a/" + app);
                        } catch { return false; }
                    }));
                    if (!frame || !belongsTo(event.source, frame)) return;
                    worker = event.source;
                    worker.postMessage({ channel, app, id, type: "update", job }, runtime);
                }
            }
            const timer = setTimeout(() => finish({ failed: app === appointmentApp || !worker,
                message: worker ? "Check " + title + " to confirm whether the update saved." :
                    "The embedded " + title + " app did not connect." }), timeoutMs);
            const watch = setInterval(() => {
                if (!current() || worker && !isCurrent()) {
                    finish({ failed: true, message: "The referral or active CRM tab changed during " + title + "." });
                }
            }, 200);
            window.addEventListener("message", receive);
        });
    }

    async function onRecord(job) {
        const current = () => normalize(new URL(location.href).searchParams.get("id")) === normalize(job.id);
        if (!current() || Date.now() > job.expires) return;
        if (job.unavailable) {
            message("Referral opened. Excel's clipboard handoff could not be read. Update Stop 1 and add the provider note manually.");
            return;
        }
        let pickup = "";
        if (job.pickupTime) {
            const outcome = await runPowerAppsStep(appointmentApp, "Appointment Setup", job, current, 80000);
            if (outcome.failed) throw Error("Appointment Setup: " + outcome.message + " Complete the pickup and provider update in CRM.");
            pickup = outcome.message + " ";
        }
        if (!job.provider || !job.note?.trim()) {
            message(job.referral + " - " + pickup + "Add the provider note manually for the email recipient.");
            return;
        }
        const outcome = await runPowerAppsStep(providerApp, "Service Provider", job, current, 160000);
        message(job.referral + " - " + pickup + (outcome.failed ? "Provider update stopped. " : "") + outcome.message);
    }

    function runProviderUpdate(job) {
        providerUpdateActive = true;
        onRecord(job)
            .catch(error => message(job.referral + " - Provider update stopped. " + error.message))
            .finally(() => { providerUpdateActive = false; });
    }

    if (referral) {
        openReferral().catch(showFailure).finally(() => clearTimeout(timeout));
    } else {
        clearTimeout(timeout);
        const stored = sessionStorage.getItem(channel);
        const url = new URL(location.href);
        if (stored && url.searchParams.get("pagetype") === "entityrecord" && url.searchParams.get("etn") === tableName) {
            sessionStorage.removeItem(channel);
            runProviderUpdate(JSON.parse(stored));
        }
    }
})();
