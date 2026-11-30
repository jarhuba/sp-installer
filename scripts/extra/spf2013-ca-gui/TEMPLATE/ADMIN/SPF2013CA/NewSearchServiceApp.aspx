<%@ Assembly Name="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Assembly Name="__SPF2013CA_ASSEMBLY__" %>
<%@ Page Language="C#" Inherits="SPF2013.CentralAdminGui.NewSearchServiceAppPage" MasterPageFile="~/_admin/admin.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register TagPrefix="wssuc" TagName="InputFormSection" src="/_controltemplates/15/InputFormSection.ascx" %>
<%@ Register TagPrefix="wssuc" TagName="InputFormControl" src="/_controltemplates/15/InputFormControl.ascx" %>
<%@ Register TagPrefix="wssuc" TagName="ButtonSection" src="/_controltemplates/15/ButtonSection.ascx" %>

<asp:Content ContentPlaceHolderId="PlaceHolderPageTitle" runat="server">
  Create Search Service Application (SharePoint Foundation 2013)
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageTitleInTitleArea" runat="server">
  Create Search Service Application (Foundation)
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageDescription" runat="server">
  Creates a Search Service Application, Proxy, and default single-server 6-component Search Topology using native SharePoint Foundation 2013 APIs.
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderAdditionalPageHead" runat="server">
  <SharePoint:FormDigest runat="server" />
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderMain" runat="server">
  <asp:Label ID="LblStatusOk" runat="server" Visible="false"
      style="display:block; padding:8px 12px; margin-bottom:12px; background-color:#dff6dd; border:1px solid #107c10; color:#0b5a0b; font-weight:bold;" />
  <asp:Label ID="LblStatusError" runat="server" Visible="false"
      style="display:block; padding:8px 12px; margin-bottom:12px; background-color:#fde7e9; border:1px solid #a4262c; color:#a4262c; font-weight:bold;" />

  <asp:Panel ID="PnlExistingWarning" runat="server" Visible="false"
      style="padding:8px 12px; margin-bottom:12px; background-color:#fff4ce; border:1px solid #d29200;">
    <asp:Literal ID="LitExistingInfo" runat="server" />
  </asp:Panel>

  <table border="0" cellspacing="0" cellpadding="0" width="100%">
    <wssuc:InputFormSection runat="server"
        Title="Search Service Application Name"
        Description="Enter the display name for the new Search Service Application. A matching Proxy will be created automatically.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server" LabelText="Name:">
          <Template_Control>
            <asp:TextBox ID="TxtServiceAppName" runat="server" CssClass="ms-input" Columns="40" MaxLength="128" />
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>

    <wssuc:InputFormSection runat="server"
        Title="Search Databases"
        Description="Specify the SQL Server instance and database name prefix. Five native Search databases will be created: Prefix, Prefix_PropertyStore, Prefix_CrawlStore, Prefix_AnalyticsReportingStore, and Prefix_LinksStore.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server" LabelText="Database Server:">
          <Template_Control>
            <asp:TextBox ID="TxtDatabaseServer" runat="server" CssClass="ms-input" Columns="40" MaxLength="128" />
          </Template_Control>
        </wssuc:InputFormControl>
        <wssuc:InputFormControl runat="server" LabelText="Database Prefix:">
          <Template_Control>
            <asp:TextBox ID="TxtDatabasePrefix" runat="server" CssClass="ms-input" Columns="40" MaxLength="80" />
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>

    <wssuc:InputFormSection runat="server"
        Title="Application Pool"
        Description="Select an existing Service Application Pool or create a dedicated Search Service Application Pool under a registered Managed Account.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server" LabelText="Application Pool Mode:">
          <Template_Control>
            <div>
              <asp:RadioButton ID="RadUseExistingPool" runat="server" GroupName="PoolMode" Text="Use existing application pool:" />
              <br />
              <asp:DropDownList ID="DdlExistingPool" runat="server" CssClass="ms-input" style="margin:4px 0 8px 20px; min-width:280px;" />
            </div>
            <div>
              <asp:RadioButton ID="RadCreateNewPool" runat="server" GroupName="PoolMode" Text="Create new application pool:" />
              <br />
              <span style="margin-left:20px;">Pool name:</span>
              <asp:TextBox ID="TxtNewPoolName" runat="server" CssClass="ms-input" Columns="35" MaxLength="128" style="margin:4px 0 4px 6px;" />
              <br />
              <span style="margin-left:20px;">Managed account:</span>
              <asp:DropDownList ID="DdlManagedAccount" runat="server" CssClass="ms-input" style="margin:4px 0 4px 6px; min-width:240px;" />
            </div>
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>

    <wssuc:InputFormSection runat="server"
        Title="Proxy &amp; Content Source Options"
        Description="Add the Search Proxy to the default proxy group and register existing content web application URLs in 'Local SharePoint sites'.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server">
          <Template_Control>
            <asp:CheckBox ID="ChkAddToDefaultProxyGroup" runat="server" Checked="true"
                Text="Add Search Service Application Proxy to the farm's default proxy group" />
            <br />
            <asp:CheckBox ID="ChkAddWebAppStartAddresses" runat="server" Checked="true"
                Text="Add existing content Web Application URLs to 'Local SharePoint sites' content source" />
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>
  </table>

  <wssuc:ButtonSection runat="server" ShowStandardCancelButton="false">
    <Template_Buttons>
      <asp:Button ID="BtnCreate" runat="server" CssClass="ms-ButtonHeightWidth" Text="OK" OnClick="BtnCreate_Click" />
      <input type="button" class="ms-ButtonHeightWidth" value="Cancel" onclick="window.location='/_admin/SPF2013CA/FoundationServicesHub.aspx';" />
    </Template_Buttons>
  </wssuc:ButtonSection>
</asp:Content>
