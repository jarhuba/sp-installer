<%@ Assembly Name="__ASSEMBLY_FULL_NAME__" %>
<%@ Assembly Name="Microsoft.SharePoint, Version=__SP_ASM_VERSION__, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Page Language="C#" Inherits="SPAdminExtensions.RenameSiteAndDbPage, __ASSEMBLY_FULL_NAME__" MasterPageFile="~/_admin/admin.master" %>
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
        .spext-wrap { max-width: 960px; font-family: "Segoe UI", Tahoma, Arial, sans-serif; }
        .spext-banner { padding: 12px 16px; margin: 0 0 16px 0; border-radius: 3px; border-left: 4px solid #0072c6; font-size: 13px; line-height: 1.5; }
        .spext-ok { background: #edf7ed; border-left-color: #2e7d32; color: #1b5e20; }
        .spext-err { background: #fdecea; border-left-color: #c62828; color: #8e1c1c; }
        .spext-warn-box { background: #fff8e1; border: 1px solid #ffe082; border-left: 4px solid #f59e0b; padding: 9px 12px; margin-top: 8px; font-size: 12.5px; color: #7c4a03; border-radius: 2px; }
        .spext-info-box { background: #eef6fc; border: 1px solid #c5dff5; border-left: 4px solid #0072c6; padding: 9px 12px; margin-top: 8px; font-size: 12.5px; color: #164873; border-radius: 2px; }
        .spext-sec { border: 1px solid #d6dce5; background: #fff; margin-bottom: 14px; border-radius: 3px; }
        .spext-sec-hdr { background: #f3f6fa; padding: 8px 14px; font-weight: 600; color: #1b3b5c; border-bottom: 1px solid #e1e6ee; font-size: 13.5px; }
        .spext-sec-body { padding: 12px 16px; }
        .spext-row { display: table; width: 100%; margin-bottom: 9px; }
        .spext-lbl { display: table-cell; width: 245px; vertical-align: top; padding-top: 5px; font-size: 12.5px; color: #333; font-weight: 600; }
        .spext-ctl { display: table-cell; vertical-align: top; }
        .spext-input { width: 420px; padding: 5px 7px; border: 1px solid #ababab; font-size: 13px; }
        .spext-input-host { width: 320px; padding: 5px 7px; border: 1px solid #ababab; font-size: 13px; }
        .spext-select { min-width: 520px; max-width: 660px; padding: 5px 6px; border: 1px solid #ababab; font-size: 13px; }
        .spext-scheme { width: 92px; padding: 5px 6px; border: 1px solid #ababab; font-size: 13px; margin-right: 4px; }
        .spext-hint { font-size: 11.5px; color: #5f6b7a; margin-top: 3px; display: block; }
        .spext-actions { margin-top: 16px; padding: 12px 0; border-top: 1px solid #d6dce5; }
        .spext-btn-primary { background: #0072c6 !important; color: #fff !important; border: 1px solid #005a9e !important; padding: 7px 20px !important; font-size: 13px !important; font-weight: 600 !important; cursor: pointer; }
        .spext-btn-primary:hover { background: #005a9e !important; }
        .spext-btn-sec { background: #f4f4f4 !important; color: #333 !important; border: 1px solid #bbb !important; padding: 7px 16px !important; font-size: 13px !important; cursor: pointer; margin-left: 8px; }
        .spext-chklist { margin: 4px 0 0 20px; padding: 0; font-size: 13px; line-height: 1.55; }
        .spext-chklist li { margin-bottom: 10px; }
        .spext-pre { background: #f8fafc; border: 1px solid #d6dce5; border-radius: 3px; padding: 8px 10px; margin: 6px 0; font-family: Consolas, monospace; font-size: 12px; white-space: pre-wrap; word-break: break-all; color: #0f172a; }
        .spext-link-btn { display: inline-block; background: #0072c6; color: #fff !important; text-decoration: none; padding: 5px 12px; border-radius: 3px; font-size: 12px; font-weight: 600; margin-top: 4px; }
        .spext-link-btn:hover { background: #005a9e; }
    </style>
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">
    <SharePoint:FormDigest runat="server" />
    <div class="spext-wrap">
        <asp:Panel ID="pnlMessage" runat="server" Visible="false">
            <asp:Literal ID="litMessage" runat="server" />
        </asp:Panel>

        <asp:Panel ID="pnlChecklist" runat="server" Visible="false">
            <asp:Literal ID="litChecklist" runat="server" />
        </asp:Panel>

        <asp:HiddenField ID="hfFarmPrefix" runat="server" />

        <!-- 1. Select Site Collection -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("RenSec1") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("RenLblSite") %></div>
                    <div class="spext-ctl">
                        <asp:DropDownList ID="ddlSite" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlSite_SelectedIndexChanged" />
                        <span class="spext-hint"><asp:Literal ID="litSiteInfo" runat="server" /></span>
                        <asp:Panel ID="pnlPathNotice" runat="server" Visible="false" CssClass="spext-info-box">
                            <asp:Literal ID="litPathNotice" runat="server" />
                        </asp:Panel>
                        <asp:Panel ID="pnlMultiSiteWarn" runat="server" Visible="false" CssClass="spext-warn-box">
                            <asp:Literal ID="litMultiSiteWarn" runat="server" />
                        </asp:Panel>
                    </div>
                </div>
            </div>
        </div>

        <!-- 2. New HNSC URL & Title -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("RenSec2") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("RenLblCurrentUrl") %></div>
                    <div class="spext-ctl" style="padding-top:4px;">
                        <asp:Literal ID="litCurrentUrl" runat="server" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("RenLblNewUrl") %></div>
                    <div class="spext-ctl">
                        <asp:DropDownList ID="ddlScheme" runat="server" CssClass="spext-scheme">
                            <asp:ListItem Value="http">http://</asp:ListItem>
                            <asp:ListItem Value="https">https://</asp:ListItem>
                        </asp:DropDownList>
                        <asp:TextBox ID="txtNewHost" runat="server" CssClass="spext-input-host" onkeyup="spextSuggestRenameDb(this.value);" />
                        <span style="font-family:Consolas,monospace;font-size:13px;color:#475569;"><asp:Literal ID="litPortAndPath" runat="server" /></span>
                        <span class="spext-hint"><%= R("RenHintNewUrl") %></span>
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("RenLblTitle") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtSiteTitle" runat="server" CssClass="spext-input" />
                        <span class="spext-hint"><%= R("RenHintTitle") %></span>
                    </div>
                </div>
            </div>
        </div>

        <!-- 3. Optional SQL Content Database Rename -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("RenSec3") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-ctl" style="padding-left:0;">
                        <asp:CheckBox ID="chkRenameDb" runat="server" AutoPostBack="true" OnCheckedChanged="chkRenameDb_CheckedChanged" />
                    </div>
                </div>
                <asp:Panel ID="pnlRenameDb" runat="server" Visible="false">
                    <div class="spext-row" style="margin-top:8px;">
                        <div class="spext-lbl"><%= R("RenLblCurDb") %></div>
                        <div class="spext-ctl" style="padding-top:4px;">
                            <asp:Literal ID="litCurDbInfo" runat="server" />
                        </div>
                    </div>
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("RenLblNewDb") %></div>
                        <div class="spext-ctl">
                            <asp:TextBox ID="txtNewDbName" runat="server" CssClass="spext-input" onchange="window.__spextRenDbManual=true;" />
                            <span class="spext-hint"><%= R("RenHintNewDb") %></span>
                        </div>
                    </div>
                </asp:Panel>
            </div>
        </div>

        <!-- 4. Post-Change Refresh -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("RenSec4") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-ctl" style="padding-left:0;">
                        <asp:CheckBox ID="chkRecyclePool" runat="server" Checked="true" />
                        <span class="spext-hint"><%= R("RenHintRecyclePool") %></span>
                    </div>
                </div>
            </div>
        </div>

        <div class="spext-actions">
            <asp:Button ID="btnApply" runat="server" CssClass="spext-btn-primary" OnClick="btnApply_Click" />
            <asp:Button ID="btnBack" runat="server" CssClass="spext-btn-sec" OnClick="btnBack_Click" CausesValidation="false" />
        </div>
    </div>

    <script type="text/javascript">
        function spextSuggestRenameDb(rawHost) {
            if (window.__spextRenDbManual) return;
            var dbEl = document.getElementById('<%= txtNewDbName.ClientID %>');
            var pfxEl = document.getElementById('<%= hfFarmPrefix.ClientID %>');
            if (!dbEl) return;
            var pfx = pfxEl ? (pfxEl.value || '') : '';
            var v = (rawHost || '').trim().replace(/^https?:\/\//i, '').split('/')[0].split(':')[0];
            if (!v) return;
            var dotIdx = v.indexOf('.');
            var slug = (dotIdx > 0 ? v.substring(0, dotIdx) : v).replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
            if (!slug) return;
            dbEl.value = (pfx + 'WSS_Content_' + slug).substring(0, 100);
        }
    </script>
</asp:Content>
