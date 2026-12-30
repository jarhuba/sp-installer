<%@ Assembly Name="__ASSEMBLY_FULL_NAME__" %>
<%@ Assembly Name="Microsoft.SharePoint, Version=__SP_ASM_VERSION__, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Page Language="C#" Inherits="SPAdminExtensions.CreateFoundationServiceAppPage, __ASSEMBLY_FULL_NAME__" MasterPageFile="~/_admin/admin.master" %>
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
        .spext-warn-box { background: #fff8e1; border: 1px solid #ffe082; color: #6d4c00; padding: 9px 12px; margin-bottom: 10px; font-size: 12.5px; border-radius: 3px; }
        .spext-sec { border: 1px solid #d6dce5; background: #fff; margin-bottom: 14px; border-radius: 3px; }
        .spext-sec-hdr { background: #f3f6fa; padding: 8px 14px; font-weight: 600; color: #1b3b5c; border-bottom: 1px solid #e1e6ee; font-size: 13.5px; }
        .spext-sec-body { padding: 12px 16px; }
        .spext-row { display: table; width: 100%; margin-bottom: 9px; }
        .spext-lbl { display: table-cell; width: 245px; vertical-align: top; padding-top: 5px; font-size: 12.5px; color: #333; font-weight: 600; }
        .spext-ctl { display: table-cell; vertical-align: top; }
        .spext-input { width: 420px; padding: 5px 7px; border: 1px solid #ababab; font-size: 13px; }
        .spext-select { min-width: 436px; padding: 5px 6px; border: 1px solid #ababab; font-size: 13px; }
        .spext-hint { font-size: 11.5px; color: #5f6b7a; margin-top: 3px; display: block; }
        .spext-rbl td { padding: 4px 14px 4px 0; font-size: 13px; }
        .spext-tbl { width: 100%; border-collapse: collapse; font-size: 12.5px; }
        .spext-tbl th, .spext-tbl td { padding: 7px 10px; border-bottom: 1px solid #e6eaf0; text-align: left; }
        .spext-tbl th { background: #f8fafc; color: #334e68; font-weight: 600; }
        .spext-badge-ok { background: #e8f5e9; color: #1b5e20; padding: 2px 8px; border-radius: 10px; font-weight: 600; font-size: 11.5px; }
        .spext-badge-warn { background: #fff3e0; color: #e65100; padding: 2px 8px; border-radius: 10px; font-weight: 600; font-size: 11.5px; }
        .spext-badge-muted { background: #f1f3f5; color: #6c757d; padding: 2px 8px; border-radius: 10px; font-size: 11.5px; }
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

        <!-- Current Farm Status -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SvcSecStatus") %></div>
            <div class="spext-sec-body" style="padding:8px 12px;">
                <asp:Literal ID="litStatusTable" runat="server" />
            </div>
        </div>

        <!-- Service Type Selection -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SvcSec1") %></div>
            <div class="spext-sec-body">
                <asp:RadioButtonList ID="rblServiceType" runat="server" RepeatDirection="Vertical" CssClass="spext-rbl" AutoPostBack="true" OnSelectedIndexChanged="rblServiceType_SelectedIndexChanged">
                    <asp:ListItem Value="search" Selected="True">Search</asp:ListItem>
                    <asp:ListItem Value="state">State</asp:ListItem>
                    <asp:ListItem Value="usage">Usage</asp:ListItem>
                    <asp:ListItem Value="subscription">Subscription</asp:ListItem>
                </asp:RadioButtonList>
            </div>
        </div>

        <!-- Service Parameters -->
        <div class="spext-sec">
            <div class="spext-sec-hdr"><%= R("SvcSec2") %></div>
            <div class="spext-sec-body">
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SvcLblName") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtServiceName" runat="server" CssClass="spext-input" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SvcLblSqlServer") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtSqlServer" runat="server" CssClass="spext-input" />
                    </div>
                </div>
                <div class="spext-row">
                    <div class="spext-lbl"><%= R("SvcLblDbBase") %></div>
                    <div class="spext-ctl">
                        <asp:TextBox ID="txtDbName" runat="server" CssClass="spext-input" />
                        <span class="spext-hint"><%= R("SvcHintDbBase") %></span>
                    </div>
                </div>

                <asp:Panel ID="pnlAppPool" runat="server">
                    <div class="spext-row">
                        <div class="spext-lbl"><%= R("SvcLblAppPool") %></div>
                        <div class="spext-ctl">
                            <asp:DropDownList ID="ddlAppPool" runat="server" CssClass="spext-select" AutoPostBack="true" OnSelectedIndexChanged="ddlAppPool_SelectedIndexChanged" />
                        </div>
                    </div>
                    <asp:Panel ID="pnlNewPool" runat="server" Visible="false">
                        <div class="spext-row">
                            <div class="spext-lbl"><%= R("SvcLblNewPoolName") %></div>
                            <div class="spext-ctl">
                                <asp:TextBox ID="txtNewPoolName" runat="server" CssClass="spext-input" />
                            </div>
                        </div>
                        <div class="spext-row">
                            <div class="spext-lbl"><%= R("SvcLblManagedAcct") %></div>
                            <div class="spext-ctl">
                                <asp:DropDownList ID="ddlManagedAccount" runat="server" CssClass="spext-select" />
                            </div>
                        </div>
                    </asp:Panel>
                </asp:Panel>

                <asp:Panel ID="pnlSearchOpts" runat="server">
                    <div class="spext-warn-box" id="divSearchWarn" runat="server" visible="false">
                        <asp:Literal ID="litSearchWarning" runat="server" />
                    </div>
                    <div class="spext-row" style="margin-top:10px;">
                        <div class="spext-lbl"><%= R("SvcLblSearchOpts") %></div>
                        <div class="spext-ctl">
                            <asp:CheckBox ID="chkSearchInitTopology" runat="server" Checked="true" /><br/>
                            <asp:CheckBox ID="chkSearchSchedule" runat="server" Checked="true" />
                        </div>
                    </div>
                </asp:Panel>

                <asp:Panel ID="pnlSubscriptionOpts" runat="server" Visible="false">
                    <div class="spext-row" style="margin-top:10px;">
                        <div class="spext-lbl"><%= R("SvcLblAppDomainSec") %></div>
                        <div class="spext-ctl">
                            <asp:CheckBox ID="chkConfigAppDomain" runat="server" Checked="true" /><br/>
                            <div style="margin-top:6px;">
                                <%= R("SvcLblDomain") %> <asp:TextBox ID="txtAppDomain" runat="server" Style="width:240px;padding:4px 6px;border:1px solid #ababab;" />
                                &nbsp;<%= R("SvcLblPrefix") %> <asp:TextBox ID="txtAppPrefix" runat="server" Style="width:80px;padding:4px 6px;border:1px solid #ababab;" />
                            </div>
                        </div>
                    </div>
                </asp:Panel>
            </div>
        </div>

        <div class="spext-actions">
            <asp:Button ID="btnCreateService" runat="server" CssClass="spext-btn-primary" OnClick="btnCreateService_Click" />
            <asp:Button ID="btnBack" runat="server" CssClass="spext-btn-sec" OnClick="btnBack_Click" CausesValidation="false" />
        </div>
    </div>
</asp:Content>
