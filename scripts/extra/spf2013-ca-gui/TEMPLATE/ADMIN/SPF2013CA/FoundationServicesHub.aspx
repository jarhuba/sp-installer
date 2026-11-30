<%@ Assembly Name="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Assembly Name="__SPF2013CA_ASSEMBLY__" %>
<%@ Page Language="C#" Inherits="SPF2013.CentralAdminGui.FoundationServicesHubPage" MasterPageFile="~/_admin/admin.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register TagPrefix="wssuc" TagName="InputFormSection" src="/_controltemplates/15/InputFormSection.ascx" %>

<asp:Content ContentPlaceHolderId="PlaceHolderPageTitle" runat="server">
  Foundation Service Applications Hub
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageTitleInTitleArea" runat="server">
  Foundation Service Applications Hub
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageDescription" runat="server">
  Provision and monitor SharePoint Foundation 2013 service applications (Search, Usage and Health Data Collection, Subscription Settings, and App Monitor) directly from Central Administration.
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderAdditionalPageHead" runat="server">
  <SharePoint:FormDigest runat="server" />
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderMain" runat="server">
  <div style="margin-bottom:12px;">
    <asp:Label ID="LblFarmInfo" runat="server" CssClass="ms-descriptiontext" />
  </div>

  <asp:Label ID="LblStatusOk" runat="server" Visible="false"
      style="display:block; padding:8px 12px; margin-bottom:12px; background-color:#dff6dd; border:1px solid #107c10; color:#0b5a0b; font-weight:bold;" />
  <asp:Label ID="LblStatusError" runat="server" Visible="false"
      style="display:block; padding:8px 12px; margin-bottom:12px; background-color:#fde7e9; border:1px solid #a4262c; color:#a4262c; font-weight:bold;" />

  <h3 class="ms-standardheader">Foundation Service Applications &amp; Unlocked CA Capabilities</h3>
  <asp:Literal ID="LitServicesTable" runat="server" />

  <asp:Literal ID="LitTopologySection" runat="server" />

  <h3 class="ms-standardheader" style="margin-top:18px;">Local Server Service Instances</h3>
  <asp:Repeater ID="RptServiceInstances" runat="server" OnItemCommand="RptServiceInstances_ItemCommand">
    <HeaderTemplate>
      <table class="ms-listviewtable" cellspacing="0" cellpadding="6" border="0" style="width:100%; border-collapse:collapse;">
        <tr class="ms-viewheadertr" style="border-bottom:1px solid #d4d4d4; text-align:left;">
          <th class="ms-vh2">Service Instance</th>
          <th class="ms-vh2">Server</th>
          <th class="ms-vh2">Status</th>
          <th class="ms-vh2">Action</th>
        </tr>
    </HeaderTemplate>
    <ItemTemplate>
      <tr style="border-bottom:1px solid #eeeeee;">
        <td><%# System.Web.HttpUtility.HtmlEncode((string)Eval("TypeName")) %></td>
        <td><%# System.Web.HttpUtility.HtmlEncode((string)Eval("ServerName")) %></td>
        <td><%# System.Web.HttpUtility.HtmlEncode((string)Eval("Status")) %></td>
        <td>
          <asp:Button runat="server" CssClass="ms-ButtonHeightWidth" Text="Start"
              CommandName="StartInstance" CommandArgument='<%# Eval("Id") %>'
              Visible='<%# !string.Equals((string)Eval("Status"), "Online", System.StringComparison.OrdinalIgnoreCase) %>' />
        </td>
      </tr>
    </ItemTemplate>
    <FooterTemplate>
      </table>
    </FooterTemplate>
  </asp:Repeater>

  <h3 class="ms-standardheader" style="margin-top:18px;">Farm Pools &amp; Managed Accounts</h3>
  <asp:Literal ID="LitPoolsAndAccounts" runat="server" />

  <div style="margin-top:16px;">
    <a href="/_admin/ServiceApplications.aspx" class="ms-commandLink">&larr; Back to Manage Service Applications</a>
    &nbsp;|&nbsp;
    <a href="/applications.aspx" class="ms-commandLink">Application Management</a>
    &nbsp;|&nbsp;
    <a href="/_admin/Server.aspx" class="ms-commandLink">Manage Services on Server</a>
  </div>
</asp:Content>
