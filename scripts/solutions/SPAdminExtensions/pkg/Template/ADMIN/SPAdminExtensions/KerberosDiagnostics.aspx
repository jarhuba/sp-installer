<%@ Assembly Name="__ASSEMBLY_FULL_NAME__" %>
<%@ Assembly Name="Microsoft.SharePoint, Version=__SP_ASM_VERSION__, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Page Language="C#" Inherits="SPAdminExtensions.KerberosDiagnosticsPage, __ASSEMBLY_FULL_NAME__" MasterPageFile="~/_admin/admin.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=__SP_ASM_VERSION__, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>

<asp:Content ContentPlaceHolderID="PlaceHolderPageTitle" runat="server">
    <asp:Literal ID="litPageTitle" runat="server" />
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderPageTitleInTitleArea" runat="server">
    <asp:Literal ID="litPageHeading" runat="server" />
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderPageDescription" runat="server">
    <asp:Literal ID="litPageDesc" runat="server" />
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderAdditionalPageHead" runat="server">
    <style type="text/css">
        .spext-wrap { max-width: 1180px; font-family: "Segoe UI", Tahoma, Arial, sans-serif; }
        .spext-banner { padding: 12px 16px; margin: 0 0 14px 0; border-radius: 3px; border-left: 4px solid #0072c6; font-size: 13px; line-height: 1.5; }
        .spext-ok { background: #edf7ed; border-left-color: #2e7d32; color: #1b5e20; }
        .spext-err { background: #fdecea; border-left-color: #c62828; color: #8e1c1c; }
        .spext-warn-box { background: #fff8e1; border: 1px solid #ffe082; color: #6d4c00; padding: 9px 12px; margin-bottom: 10px; font-size: 12.5px; border-radius: 3px; }
        .spext-kpi-grid { display: table; width: 100%; table-layout: fixed; border-spacing: 8px 0; margin: 0 -8px 14px -8px; }
        .spext-kpi { display: table-cell; background: #fff; border: 1px solid #d6dce5; border-top: 3px solid #0072c6; border-radius: 3px; padding: 10px 12px; vertical-align: top; }
        .spext-kpi-ok { border-top-color: #2e7d32; }
        .spext-kpi-warn { border-top-color: #ef6c00; }
        .spext-kpi-err { border-top-color: #c62828; }
        .spext-kpi-neutral { border-top-color: #0072c6; }
        .spext-kpi-lbl { font-size: 11.5px; color: #5f6b7a; margin-bottom: 4px; }
        .spext-kpi-val { font-size: 16px; font-weight: 700; color: #1b3b5c; word-break: break-word; }
        .spext-sec { border: 1px solid #d6dce5; background: #fff; margin-bottom: 14px; border-radius: 3px; }
        .spext-sec-hdr { background: #f3f6fa; padding: 8px 14px; font-weight: 600; color: #1b3b5c; border-bottom: 1px solid #e1e6ee; font-size: 13.5px; }
        .spext-sec-body { padding: 10px 14px; }
        .spext-tbl { width: 100%; border-collapse: collapse; font-size: 12.5px; }
        .spext-tbl th, .spext-tbl td { padding: 8px 10px; border-bottom: 1px solid #e6eaf0; text-align: left; vertical-align: top; }
        .spext-tbl th { background: #f8fafc; color: #334e68; font-weight: 600; }
        .spext-badge-ok { background: #e8f5e9; color: #1b5e20; padding: 2px 8px; border-radius: 10px; font-weight: 600; font-size: 11.5px; display: inline-block; margin-bottom: 2px; }
        .spext-badge-warn { background: #fff3e0; color: #e65100; padding: 2px 8px; border-radius: 10px; font-weight: 600; font-size: 11.5px; display: inline-block; margin-bottom: 2px; }
        .spext-badge-err { background: #ffebee; color: #b71c1c; padding: 2px 8px; border-radius: 10px; font-weight: 600; font-size: 11.5px; display: inline-block; margin-bottom: 2px; }
        .spext-badge-muted { background: #f1f3f5; color: #5f6b7a; padding: 2px 8px; border-radius: 10px; font-size: 11.5px; display: inline-block; margin-bottom: 2px; }
        .spext-code { font-family: Consolas, "Courier New", monospace; font-size: 11.5px; background: #f4f6f8; padding: 1px 4px; border-radius: 2px; }
        .spext-pre { width: 100%; box-sizing: border-box; font-family: Consolas, "Courier New", monospace; font-size: 12px; background: #0f172a; color: #e2e8f0; border: 1px solid #334155; padding: 10px; border-radius: 3px; resize: vertical; }
        .spext-toolbar { margin-bottom: 12px; }
        .spext-btn-primary { background: #0072c6 !important; color: #fff !important; border: 1px solid #005a9e !important; padding: 6px 16px !important; font-size: 12.5px !important; font-weight: 600 !important; cursor: pointer; }
        .spext-btn-primary:hover { background: #005a9e !important; }
        .spext-btn-sec { background: #f4f4f4 !important; color: #333 !important; border: 1px solid #bbb !important; padding: 6px 14px !important; font-size: 12.5px !important; cursor: pointer; margin-left: 6px; }
        .spext-btn-del { background: #fff !important; color: #b71c1c !important; border: 1px solid #e57373 !important; padding: 3px 10px !important; font-size: 12px !important; border-radius: 2px; cursor: pointer; }
        .spext-btn-del:hover { background: #ffebee !important; }
        .spext-btn-del:disabled { color: #aaa !important; border-color: #ddd !important; background: #f8f9fa !important; cursor: not-allowed; }
        .spext-input { width: 340px; padding: 5px 7px; border: 1px solid #ababab; font-size: 12.5px; }
        .spext-hint { font-size: 11.5px; color: #5f6b7a; margin-top: 4px; display: block; }
        .spext-spn-meta { background: #f8fafc; border: 1px solid #e1e6ee; border-radius: 3px; padding: 10px 12px; margin-bottom: 10px; font-size: 12.5px; line-height: 1.8; }
        .spext-spn-add { margin-top: 10px; padding-top: 10px; border-top: 1px solid #e6eaf0; }
        .spext-select { min-width: 340px; padding: 5px 6px; border: 1px solid #ababab; font-size: 12.5px; margin-right: 8px; }
        .spext-cmd-hdr { display: flex; justify-content: space-between; align-items: center; margin: 10px 0 5px 0; font-weight: 600; font-size: 12.5px; color: #334e68; }
    </style>
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">
    <SharePoint:FormDigest runat="server" />
    <div class="spext-wrap">
        <asp:Panel ID="pnlMessage" runat="server" Visible="false">
            <asp:Literal ID="litMessage" runat="server" />
        </asp:Panel>

        <div class="spext-toolbar">
            <asp:Button ID="btnRefresh" runat="server" CssClass="spext-btn-primary" OnClick="btnRefresh_Click" CausesValidation="false" />
            <asp:Button ID="btnBack" runat="server" CssClass="spext-btn-sec" OnClick="btnBack_Click" CausesValidation="false" />
        </div>

        <asp:Literal ID="litKpiStrip" runat="server" />

        <!-- 1. Web Applications -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("KerbSec1") %></div>
            <div class="spext-sec-body" style="padding:8px 10px;">
                <asp:Literal ID="litWebAppsTable" runat="server" />
            </div>
        </div>

        <!-- 2. Hostnames DNS & HTTP SPN -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("KerbSec2") %></div>
            <div class="spext-sec-body" style="padding:8px 10px;">
                <asp:Literal ID="litHostsTable" runat="server" />
            </div>
        </div>

        <!-- 2B. Per-Account AD SPN Viewer & Editor -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("KerbSecSpnMgr") %></div>
            <div class="spext-sec-body">
                <div class="spext-spn-meta">
                    <div>
                        <strong><%= R("KerbLblCurrentUser") %></strong>
                        <code><asp:Literal ID="litCurrentUser" runat="server" /></code>
                        &nbsp;&nbsp;|&nbsp;&nbsp;
                        <strong><%= R("KerbLblSelectAcct") %></strong>&nbsp;
                        <asp:DropDownList ID="ddlSpnAccount" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlSpnAccount_SelectedIndexChanged" />
                    </div>
                    <div style="margin-top:4px;">
                        <strong><%= R("KerbLblPermStatus") %></strong>&nbsp;
                        <asp:Literal ID="litSpnPermBanner" runat="server" />
                    </div>
                    <asp:Panel ID="pnlCallerCreds" runat="server" Visible="false" style="margin-top:6px;">
                        <strong><%= R("KerbLblCallerPwd") %></strong>&nbsp;
                        <asp:TextBox ID="txtCallerPwd" runat="server" TextMode="Password" autocomplete="off" Style="width:220px;padding:4px 6px;border:1px solid #ababab;font-size:12.5px;" />
                    </asp:Panel>
                </div>

                <asp:Literal ID="litAccountSpnTable" runat="server" />

                <div class="spext-spn-add">
                    <strong><%= R("KerbLblNewSpn") %></strong>&nbsp;
                    <asp:TextBox ID="txtNewSpn" runat="server" CssClass="spext-input" placeholder="HTTP/site.domain.local" />
                    <asp:Button ID="btnAddSpn" runat="server" CssClass="spext-btn-primary" OnClick="btnAddSpn_Click" style="margin-left:6px;" />
                    <asp:Button ID="btnAddMissingSpns" runat="server" CssClass="spext-btn-sec" OnClick="btnAddMissingSpns_Click" Visible="false" />
                    <span class="spext-hint"><%= R("KerbHintNewSpn") %></span>
                </div>

                <asp:HiddenField ID="hfMissingSpnsCsv" runat="server" />
                <asp:HiddenField ID="hfDeleteSpn" runat="server" />
                <asp:Button ID="btnHiddenDeleteSpn" runat="server" OnClick="btnDeleteSpn_Click" CausesValidation="false" style="display:none;" />
            </div>
        </div>

        <!-- 3. SQL Alias & MSSQLSvc SPN -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("KerbSec3") %></div>
            <div class="spext-sec-body" style="padding:8px 10px;">
                <asp:Literal ID="litSqlTable" runat="server" />
            </div>
        </div>

        <!-- 4. Remediation & Quick Switch -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("KerbSec4") %></div>
            <div class="spext-sec-body">
                <div style="margin-bottom:12px;">
                    <strong><%= R("KerbLblQuickSwitch") %></strong>&nbsp;
                    <asp:DropDownList ID="ddlTargetWebApp" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlTargetWebApp_SelectedIndexChanged" />
                    <asp:Button ID="btnEnableKerberos" runat="server" CssClass="spext-btn-primary" OnClick="btnEnableKerberos_Click" />
                    <asp:Button ID="btnSwitchNtlm" runat="server" CssClass="spext-btn-sec" OnClick="btnSwitchNtlm_Click" />
                </div>

                <div class="spext-cmd-hdr">
                    <span><%= R("KerbLblAdCmds") %></span>
                    <button type="button" class="spext-btn-sec" onclick="spextCopyBox('<%= txtAdCommands.ClientID %>', this);"><%= R("KerbBtnCopy") %></button>
                </div>
                <asp:TextBox ID="txtAdCommands" runat="server" TextMode="MultiLine" Rows="5" ReadOnly="true" CssClass="spext-pre" />

                <div class="spext-cmd-hdr">
                    <span><%= R("KerbLblWfeCmds") %></span>
                    <button type="button" class="spext-btn-sec" onclick="spextCopyBox('<%= txtWfeCommands.ClientID %>', this);"><%= R("KerbBtnCopy") %></button>
                </div>
                <asp:TextBox ID="txtWfeCommands" runat="server" TextMode="MultiLine" Rows="10" ReadOnly="true" CssClass="spext-pre" />
            </div>
        </div>
    </div>

    <script type="text/javascript">
        function spextCopyBox(id, btn) {
            var el = document.getElementById(id);
            if (!el) return;
            el.select();
            try {
                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(el.value);
                } else {
                    document.execCommand('copy');
                }
            } catch (e) {
                try { document.execCommand('copy'); } catch (e2) {}
            }
            if (btn) {
                var orig = btn.innerText;
                btn.innerText = '<%= RJs("KerbCopiedMsg") %>';
                setTimeout(function () { btn.innerText = orig; }, 1600);
            }
        }
        function spextDeleteSpn(spnVal, confirmMsg) {
            if (!spnVal) return;
            if (!window.confirm(confirmMsg || ('Delete ' + spnVal + '?'))) return;
            var hf = document.getElementById('<%= hfDeleteSpn.ClientID %>');
            var btn = document.getElementById('<%= btnHiddenDeleteSpn.ClientID %>');
            if (hf && btn) {
                hf.value = spnVal;
                btn.click();
            }
        }
    </script>
</asp:Content>
