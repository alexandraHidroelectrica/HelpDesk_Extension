import { Log } from '@microsoft/sp-core-library';
import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';

import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/site-users/web';

import * as strings from 'HideControlsApplicationCustomizerStrings';

const LOG_SOURCE: string = 'HideControlsApplicationCustomizer';

export interface IHideControlsApplicationCustomizerProperties {
  // no custom properties
}

export default class HideControlsApplicationCustomizer
  extends BaseApplicationCustomizer<IHideControlsApplicationCustomizerProperties> {

  private _hideIntervalId: number | undefined;

  @override
  public async onInit(): Promise<void> {
    console.log('[HideControls] ========== INITIALIZATION START ==========');
    console.log('[HideControls] Extension initialized:', strings.Title);
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    // ---------------------------------------------
    // 🔵 Dynamic homepage support for Dev & Prod
    // ---------------------------------------------
    const siteUrl = this.context.pageContext.web.absoluteUrl;
    const home = siteUrl;
    const homeLower = home.toLowerCase();
    const url = window.location.href.toLowerCase();
    
    console.log('[HideControls] Site URL:', siteUrl);
    console.log('[HideControls] Home URL:', home);
    console.log('[HideControls] Current URL:', window.location.href);

    // ---------------------------------------------
    // 🔥 EARLY BLOCK BEFORE PAGE LOADS
    // Prevent users from seeing Site Contents, lists,
    // libraries BEFORE redirect logic completes.
    // EXCEPTION: Allow attachment file access
    // ---------------------------------------------
    console.log('[HideControls] Checking if URL is attachment file access...');
    const isAttachmentFileAccess = this._isAttachmentFileAccess(url);
    console.log('[HideControls] Is attachment file access:', isAttachmentFileAccess);

    const earlyRestricted = [
      "/lists/",
      "/list/",
      "/_layouts/15/",
      "/allitems.aspx",
      "/siteassets/",
      "/style library/",
      "/documents/",
      "/ghiduri/",
      "/documente%20it/",
      "/formulare%20it/",
      "/library/",
      "viewlsts.aspx",
      "settings.aspx"
    ];

    let earlyMatch = false;
    for (let i = 0; i < earlyRestricted.length; i++) {
      if (url.indexOf(earlyRestricted[i].toLowerCase()) !== -1) {
        console.log('[HideControls] Early match found for pattern:', earlyRestricted[i]);
        earlyMatch = true;
        break;
      }
    }

    console.log('[HideControls] Early match result:', earlyMatch);
    console.log('[HideControls] Is home URL:', url.indexOf(homeLower) !== -1);

    // Hide the page immediately for non-home restricted URLs
    // BUT allow attachment file access
    if (earlyMatch && url.indexOf(homeLower) === -1 && !isAttachmentFileAccess) {
      console.log('[HideControls] 🔒 Hiding page early (restricted URL detected)');
      document.body.style.display = "none";
    } else {
      console.log('[HideControls] ✅ Not hiding page early');
    }

    // ---------------------------------------------
    // 🔵 PRIVILEGED GROUP CHECK
    // ---------------------------------------------
    console.log('[HideControls] Starting privileged group check...');
    let isPrivilegedUser = false;

    try {
      console.log('[HideControls] Initializing PnP SP context...');
      const sp = spfi().using(SPFx(this.context));

      // Get SP group memberships
      console.log('[HideControls] Fetching current user groups...');
      const groups = await sp.web.currentUser.groups();
      const titles: string[] = groups.map(g => g.Title);
      console.log('[HideControls] User group count:', groups.length);

      console.log('[HideControls] Current user groups:', titles);

      // Allowed groups
      const privilegedGroups: string[] = [
        'CyberMicrosoftAzure',
        'HelpDesk Dev Owners',
        'Helpdesk-Managers'
      ];

      console.log('[HideControls] Privileged groups to check:', privilegedGroups);

      // Check membership (ES5-safe)
      isPrivilegedUser = titles.some(t => privilegedGroups.indexOf(t) !== -1);

      console.log('[HideControls] User privileged =', isPrivilegedUser);

    } catch (e) {
      console.error('[HideControls] ❌ Error checking SP groups:', e);
      console.error('[HideControls] Error details:', JSON.stringify(e));
      isPrivilegedUser = false;
    }

    // ---------------------------------------------
    // 🔥 APPLY REDIRECT / RESTORE PAGE
    // ---------------------------------------------
    console.log('[HideControls] Applying URL protection logic...');
    this._protectRestrictedUrls(isPrivilegedUser, homeLower);

    // If privileged → restore hidden content now
    if (isPrivilegedUser) {
      console.log('[HideControls] ✅ Privileged user → restoring page display');
      document.body.style.display = "";
      console.log('[HideControls] Privileged user → full access granted');
    } else {
      // Non-privileged → hide gear + site contents
      console.log('[HideControls] 🔒 Non-privileged user → hiding settings + site contents');
      this._startHidingLoop();
    }

    console.log('[HideControls] ========== INITIALIZATION COMPLETE ==========');
    return Promise.resolve();
  }

  /**
   * Redirect non-privileged users away from restricted URLs.
   * EXCEPTION: Allow attachment file viewing/downloading.
   */
  private _protectRestrictedUrls(isPrivileged: boolean, homeLower: string): void {
    console.log('[HideControls] _protectRestrictedUrls called, isPrivileged:', isPrivileged);
    
    if (isPrivileged) {
      console.log('[HideControls] User is privileged, skipping URL protection');
      return;
    }

    const url = window.location.href.toLowerCase();
    console.log('[HideControls] Checking URL protection for:', url);

    // Allow the homepage
    if (url.indexOf(homeLower) !== -1) {
      console.log('[HideControls] ✅ Homepage detected, allowing access');
      document.body.style.display = "";
      return;
    }

    // ⚡ Allow attachment file access (viewing/downloading)
    console.log('[HideControls] Checking attachment file access...');
    if (this._isAttachmentFileAccess(url)) {
      document.body.style.display = "";
      console.log('[HideControls] ✅ Allowing attachment file access:', url);
      return;
    } else {
      console.log('[HideControls] Not an attachment file access');
    }

    // URLs that normal users should NOT access directly
    const restrictedPatterns = [
      "/lists/",
      "/list/",
      "/_layouts/15/",
      "/allitems.aspx",
      "/siteassets/",
      "/style library/",
      "/documents/",
      "/ghiduri/",
      "/documente%20it/",
      "/formulare%20it/",
      "/library/",
      "viewlsts.aspx",
      "settings.aspx"
    ];

    let matched = false;

    console.log('[HideControls] Checking against', restrictedPatterns.length, 'restricted patterns...');
    for (let i = 0; i < restrictedPatterns.length; i++) {
      if (url.indexOf(restrictedPatterns[i].toLowerCase()) !== -1) {
        console.log('[HideControls] 🚫 Restricted pattern matched:', restrictedPatterns[i]);
        matched = true;
        break;
      }
    }

    if (matched) {
      console.warn("[HideControls] ⚠️ REDIRECTING unauthorized user from:", url);
      console.warn("[HideControls] Redirecting to home:", homeLower);
      window.location.href = homeLower; // dynamic environment-safe
    } else {
      console.log('[HideControls] ✅ No restricted patterns matched, restoring page display');
      // If no redirect, restore page display
      document.body.style.display = "";
    }
  }

  /**
   * Hides Settings gear + Site Contents for non-privileged users.
   */
  private _startHidingLoop(): void {
    console.log('[HideControls] Starting hiding loop for UI elements...');
    
    const hideOnce = (): void => {

      // --- Hide Settings gear ---
      let settingsBtn =
        document.querySelector('#O365_MainLink_Settings') as HTMLElement | null;

      if (!settingsBtn) {
        settingsBtn =
          (document.querySelector('button[data-automationid="O365_MainLink_Settings"]') as HTMLElement | null) ||
          (document.querySelector('button[aria-label*="Settings"]') as HTMLElement | null) ||
          null;
      }

      if (settingsBtn) {
        settingsBtn.style.display = 'none';
        settingsBtn.style.visibility = 'hidden';
        settingsBtn.setAttribute('aria-hidden', 'true');
        console.log('[HideControls] ✓ Settings gear hidden');
      } else {
        console.log('[HideControls] Settings gear not found in DOM (may load later)');
      }

      // --- Hide Site Contents link ---
      let siteContents =
        document.querySelector('a[href*="viewlsts.aspx"]') as HTMLElement | null;

      if (!siteContents) {
        siteContents =
          (document.querySelector('a[data-automationid="SiteContents"]') as HTMLElement | null) ||
          null;
      }

      if (siteContents) {
        siteContents.style.display = 'none';
        siteContents.style.visibility = 'hidden';
        siteContents.setAttribute('aria-hidden', 'true');
        console.log('[HideControls] ✓ Site Contents link hidden');
      } else {
        console.log('[HideControls] Site Contents link not found in DOM (may load later)');
      }
    };

    // Run now + repeatedly because suite bar loads async
    console.log('[HideControls] Running initial hide operation...');
    hideOnce();

    let runs = 0;
    const maxRuns = 40;

    console.log('[HideControls] Starting interval timer (250ms, max', maxRuns, 'runs)');
    this._hideIntervalId = window.setInterval(() => {
      hideOnce();

      runs++;
      if (runs >= maxRuns && this._hideIntervalId) {
        console.log('[HideControls] Hide loop completed after', maxRuns, 'runs');
        window.clearInterval(this._hideIntervalId);
        this._hideIntervalId = undefined;
      }

    }, 250);
  }

  /**
   * Check if URL is accessing an attachment file (not browsing library).
   * Allows: Office viewer, PDF viewer, direct downloads
   * Blocks: Library views, Forms, Settings pages
   */
  private _isAttachmentFileAccess(url: string): boolean {
    console.log('[HideControls] _isAttachmentFileAccess checking URL:', url);
    const urlLower = url.toLowerCase();

    // ❌ Block library browsing pages
    if (urlLower.indexOf('allitems.aspx') !== -1) {
      console.log('[HideControls] Blocked: allitems.aspx detected');
      return false;
    }
    if (urlLower.indexOf('/forms/') !== -1) {
      console.log('[HideControls] Blocked: /forms/ detected');
      return false;
    }
    if (urlLower.indexOf('/_layouts/15/start.aspx') !== -1) {
      console.log('[HideControls] Blocked: start.aspx detected');
      return false;
    }
    if (urlLower.indexOf('viewlsts.aspx') !== -1) {
      console.log('[HideControls] Blocked: viewlsts.aspx detected');
      return false;
    }
    if (urlLower.indexOf('settings.aspx') !== -1) {
      console.log('[HideControls] Blocked: settings.aspx detected');
      return false;
    }
    if (urlLower.indexOf('/_layouts/15/listgeneralsettings.aspx') !== -1) {
      console.log('[HideControls] Blocked: listgeneralsettings.aspx detected');
      return false;
    }

    // ✅ Allow SharePoint Office Online / PDF viewers
    if (urlLower.indexOf('wopiframe.aspx') !== -1 || urlLower.indexOf('wopiframe2.aspx') !== -1) {
      console.log('[HideControls] WOPI frame detected');
      // Only allow if it references Attachments library
      if (urlLower.indexOf('/attachments/') !== -1 || urlLower.indexOf('%2fattachments%2f') !== -1) {
        console.log('[HideControls] ✅ Allowed: WOPI frame for Attachments library');
        return true;
      } else {
        console.log('[HideControls] Blocked: WOPI frame not for Attachments library');
      }
    }

    // ✅ Allow download handler
    if (urlLower.indexOf('download.aspx') !== -1) {
      console.log('[HideControls] Download handler detected');
      if (urlLower.indexOf('/attachments/') !== -1 || urlLower.indexOf('%2fattachments%2f') !== -1) {
        console.log('[HideControls] ✅ Allowed: Download from Attachments library');
        return true;
      } else {
        console.log('[HideControls] Blocked: Download not from Attachments library');
      }
    }

    // ✅ Allow Word/Excel/PowerPoint online viewer
    if (urlLower.indexOf('/_layouts/15/doc.aspx') !== -1 || urlLower.indexOf('/_layouts/15/wordviewerframe.aspx') !== -1) {
      console.log('[HideControls] Office document viewer detected');
      if (urlLower.indexOf('/attachments/') !== -1 || urlLower.indexOf('%2fattachments%2f') !== -1) {
        console.log('[HideControls] ✅ Allowed: Office viewer for Attachments library');
        return true;
      } else {
        console.log('[HideControls] Blocked: Office viewer not for Attachments library');
      }
    }

    // ✅ Allow direct file URLs with common extensions
    const fileExtensions = [
      '.pdf', '.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx',
      '.txt', '.csv', '.zip', '.rar', '.7z',
      '.jpg', '.jpeg', '.png', '.gif', '.bmp', '.svg',
      '.mp4', '.avi', '.mov', '.wmv',
      '.msg', '.eml'
    ];

    for (let i = 0; i < fileExtensions.length; i++) {
      if (urlLower.indexOf(fileExtensions[i]) !== -1) {
        console.log('[HideControls] File extension detected:', fileExtensions[i]);
        // Only allow if from Attachments library
        if (urlLower.indexOf('/attachments/') !== -1 || urlLower.indexOf('%2fattachments%2f') !== -1) {
          console.log('[HideControls] ✅ Allowed: Direct file access from Attachments library');
          return true;
        } else {
          console.log('[HideControls] Blocked: File not from Attachments library');
        }
      }
    }

    console.log('[HideControls] ❌ Not an attachment file access (no criteria matched)');
    return false;
  }

  public onDispose(): void {
    console.log('[HideControls] onDispose called - cleaning up resources');
    if (this._hideIntervalId) {
      console.log('[HideControls] Clearing hide interval timer');
      window.clearInterval(this._hideIntervalId);
    }
    console.log('[HideControls] Disposal complete');
  }
}
