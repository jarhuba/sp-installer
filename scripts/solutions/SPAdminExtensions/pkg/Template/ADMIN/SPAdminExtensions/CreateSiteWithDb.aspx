<%@ Assembly Name="__ASSEMBLY_FULL_NAME__" %>
<%@ Assembly Name="Microsoft.SharePoint, Version=__SP_ASM_VERSION__, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Page Language="C#" Inherits="SPAdminExtensions.CreateSiteWithDbPage, __ASSEMBLY_FULL_NAME__" MasterPageFile="~/_admin/admin.master" %>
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
        .spext-wrap { max-width: 920px; font-family: "Segoe UI", Tahoma, Arial, sans-serif; }
        .spext-banner { padding: 12px 16px; margin: 0 0 16px 0; border-radius: 3px; border-left: 4px solid #0072c6; font-size: 13px; line-height: 1.5; }
        .spext-ok { background: #edf7ed; border-left-color: #2e7d32; color: #1b5e20; }
        .spext-err { background: #fdecea; border-left-color: #c62828; color: #8e1c1c; }
        .spext-sec { border: 1px solid #d6dce5; background: #fff; margin-bottom: 14px; border-radius: 3px; }
        .spext-sec-hdr { background: #f3f6fa; padding: 8px 14px; font-weight: 600; color: #1b3b5c; border-bottom: 1px solid #e1e6ee; font-size: 13.5px; }
        .spext-sec-body { padding: 12px 16px; }
        .spext-row { display: table; width: 100%; margin-bottom: 9px; }
        .spext-lbl { display: table-cell; width: 245px; vertical-align: top; padding-top: 5px; font-size: 12.5px; color: #333; font-weight: 600; }
        .spext-ctl { display: table-cell; vertical-align: top; }
        .spext-input { width: 420px; padding: 5px 7px; border: 1px solid #ababab; font-size: 13px; }
        .spext-input-sm { width: 110px; padding: 5px 7px; border: 1px solid #ababab; font-size: 13px; }
        .spext-select { min-width: 436px; padding: 5px 6px; border: 1px solid #ababab; font-size: 13px; }
        .spext-hint { font-size: 11.5px; color: #5f6b7a; margin-top: 3px; display: block; }
        .spext-rbl td { padding-right: 18px; font-size: 13px; }
        .spext-actions { margin-top: 16px; padding: 12px 0; border-top: 1px solid #d6dce5; }
        .spext-btn-primary { background: #0072c6 !important; color: #fff !important; border: 1px solid #005a9e !important; padding: 7px 20px !important; font-size: 13px !important; font-weight: 600 !important; cursor: pointer; }
        .spext-btn-primary:hover { background: #005a9e !important; }
        .spext-btn-sec { background: #f4f4f4 !important; color: #333 !important; border: 1px solid #bbb !important; padding: 7px 16px !important; font-size: 13px !important; cursor: pointer; margin-left: 8px; }
    </style>
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">
    <SharePoint:FormDigest runat="server" />
    <div class="spext-wrap">
        <asp:Panel ID="pnlMessage" runat="server" Visible="false">
            <asp:Literal ID="litMessage" runat="server" />
        </asp:Panel>

        <!-- 1. Web Application -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SiteSec1") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblWebApp") %></div>
                    <div class="spext-ctl">
                        <asp:DropDownList ID="ddlWebApp" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlWebApp_SelectedIndexChanged" />
                        <span class="spext-hint"><asp:Literal ID="litWebAppInfo" runat="server" /></span>
                    </div>
                </div>
            </div>
        </div>

        <!-- 2. Site Collection Address -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SiteSec2") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblMode") %></div>
                    <div class="spext-ctl">
                        <asp:RadioButtonList ID="rblSiteMode" runat="server" RepeatDirection="Horizontal" CssClass="spext-rbl" AutoPostBack="true" OnSelectedIndexChanged="rblSiteMode_SelectedIndexChanged">
                            <asp:ListItem Value="HNSC" Selected="True">HNSC</asp:ListItem>
                            <asp:ListItem Value="PATH">Path</asp:ListItem>
                        </asp:RadioButtonList>
                    </div>
                </div>

                <asp:Panel ID="pnlHnscUrl" runat="server">
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblHnscUrl") %></div>
                        <div class="spext-ctl">
                            <asp:TextBox ID="txtHnscUrl" runat="server" CssClass="spext-input" placeholder="http://site.domain.local" onkeyup="spextSuggestDbName(this.value);" />
                            <span class="spext-hint"><%= R("SiteHintHnscUrl") %></span>
                        </div>
                    </div>
                </asp:Panel>

                <asp:Panel ID="pnlPathUrl" runat="server" Visible="false">
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblManagedPath") %></div>
                        <div class="spext-ctl">
                            <asp:Literal ID="litPathBaseUrl" runat="server" />
                            <asp:DropDownList ID="ddlManagedPath" runat="server" AutoPostBack="true" OnSelectedIndexChanged="ddlManagedPath_SelectedIndexChanged" Style="padding:5px;border:1px solid #ababab;margin:0 4px;" />
                            <asp:TextBox ID="txtRelativePath" runat="server" Style="width:200px;padding:5px 7px;border:1px solid #ababab;" placeholder="site" onkeyup="spextSuggestDbName(this.value);" />
                        </div>
                    </div>
                </asp:Panel>
            </div>
        </div>

        <!-- 3. Content Database -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SiteSec3") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblDbOption") %></div>
                    <div class="spext-ctl">
                        <asp:RadioButtonList ID="rblDbMode" runat="server" RepeatDirection="Horizontal" CssClass="spext-rbl" AutoPostBack="true" OnSelectedIndexChanged="rblDbMode_SelectedIndexChanged">
                            <asp:ListItem Value="NEW" Selected="True">NEW</asp:ListItem>
                            <asp:ListItem Value="EXISTING">EXISTING</asp:ListItem>
                        </asp:RadioButtonList>
                    </div>
                </div>

                <asp:HiddenField ID="hfFarmPrefix" runat="server" />

                <asp:Panel ID="pnlNewDb" runat="server">
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblSqlServer") %></div>
                        <div class="spext-ctl">
                            <asp:TextBox ID="txtSqlServer" runat="server" CssClass="spext-input" />
                        </div>
                    </div>
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblNewDbName") %></div>
                        <div class="spext-ctl">
                            <asp:TextBox ID="txtNewDbName" runat="server" CssClass="spext-input" onchange="window.__spextDbManual=true;" />
                            <span class="spext-hint"><%= R("SiteHintNewDbName") %></span>
                        </div>
                    </div>
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblCapacity") %></div>
                        <div class="spext-ctl">
                            <%= R("SiteLblWarning") %> <asp:TextBox ID="txtWarnSites" runat="server" CssClass="spext-input-sm" />
                            &nbsp;&nbsp;<%= R("SiteLblMax") %> <asp:TextBox ID="txtMaxSites" runat="server" CssClass="spext-input-sm" />
                            <span class="spext-hint"><%= R("SiteHintCapacity") %></span>
                        </div>
                    </div>
                </asp:Panel>

                <asp:Panel ID="pnlExistingDb" runat="server" Visible="false">
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SiteLblExistingDb") %></div>
                        <div class="spext-ctl">
                            <asp:DropDownList ID="ddlExistingDb" runat="server" CssClass="spext-select" />
                        </div>
                    </div>
                </asp:Panel>
            </div>
        </div>

        <!-- 4. Site Details & Administrators -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SiteSec4") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblTitle") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtSiteTitle" runat="server" CssClass="spext-input" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblDescription") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtSiteDescription" runat="server" CssClass="spext-input" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblLanguage") %></div>
                    <div class="spext-ctl">
                        <asp:DropDownList ID="ddlLanguage" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlLanguage_SelectedIndexChanged" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblTemplate") %></div>
                    <div class="spext-ctl">
                        <asp:DropDownList ID="ddlTemplate" runat="server" CssClass="spext-select" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblPrimaryAdmin") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtPrimaryAdmin" runat="server" CssClass="spext-input" />
                        <span class="spext-hint"><%= R("SiteHintPrimaryAdmin") %></span>
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SiteLblSecondaryAdmin") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtSecondaryAdmin" runat="server" CssClass="spext-input" />
                    </div>
                </div>
            </div>
        </div>

        <div class="spext-actions">
            <asp:Button ID="btnCreate" runat="server" CssClass="spext-btn-primary" OnClick="btnCreate_Click" />
            <asp:Button ID="btnCancel" runat="server" CssClass="spext-btn-sec" OnClick="btnCancel_Click" CausesValidation="false" />
        </div>
    </div>

    <script type="text/javascript">
        function spextSuggestDbName(rawVal) {
            if (window.__spextDbManual) return;
            var dbEl = document.getElementById('<%= txtNewDbName.ClientID %>');
            var pfxEl = document.getElementById('<%= hfFarmPrefix.ClientID %>');
            if (!dbEl) return;
            var pfx = pfxEl ? (pfxEl.value || '') : '';
            var v = (rawVal || '').trim();
            if (!v) return;
            v = v.replace(/^https?:\/\//i, '');
            var slashIdx = v.indexOf('/');
            var slug = '';
            if (slashIdx >= 0 && v.length > slashIdx + 1) {
                var parts = v.substring(slashIdx + 1).split('/').filter(Boolean);
                slug = parts.length > 0 ? parts[parts.length - 1] : v.substring(0, slashIdx);
            } else {
                var hostOnly = v.split(':')[0];
                var dotIdx = hostOnly.indexOf('.');
                slug = dotIdx > 0 ? hostOnly.substring(0, dotIdx) : hostOnly;
            }
            slug = slug.replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
            if (!slug) slug = 'NewSite';
            dbEl.value = (pfx + 'WSS_Content_' + slug).substring(0, 100);
        }
    </script>
</asp:Content>
