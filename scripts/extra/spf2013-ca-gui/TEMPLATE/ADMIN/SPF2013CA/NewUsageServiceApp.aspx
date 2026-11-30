<%@ Assembly Name="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Assembly Name="__SPF2013CA_ASSEMBLY__" %>
<%@ Page Language="C#" Inherits="SPF2013.CentralAdminGui.NewUsageServiceAppPage" MasterPageFile="~/_admin/admin.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register TagPrefix="wssuc" TagName="InputFormSection" src="/_controltemplates/15/InputFormSection.ascx" %>
<%@ Register TagPrefix="wssuc" TagName="InputFormControl" src="/_controltemplates/15/InputFormControl.ascx" %>
<%@ Register TagPrefix="wssuc" TagName="ButtonSection" src="/_controltemplates/15/ButtonSection.ascx" %>

<asp:Content ContentPlaceHolderId="PlaceHolderPageTitle" runat="server">
  Create Usage and Health Data Collection Service
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageTitleInTitleArea" runat="server">
  Create Usage and Health Data Collection Service
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageDescription" runat="server">
  Provisions the Usage and Health Data Collection Service Application, Proxy, and logging database via GUI.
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
        Title="Service Application Name"
        Description="Specify the display name for the Usage and Health Data Collection Service Application.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server" LabelText="Name:">
          <Template_Control>
            <asp:TextBox ID="TxtServiceAppName" runat="server" CssClass="ms-input" Columns="40" MaxLength="128" />
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>

    <wssuc:InputFormSection runat="server"
        Title="Logging Database"
        Description="Specify the SQL Server and database name for storing usage and health telemetry.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server" LabelText="Database Server:">
          <Template_Control>
            <asp:TextBox ID="TxtDatabaseServer" runat="server" CssClass="ms-input" Columns="40" MaxLength="128" />
          </Template_Control>
        </wssuc:InputFormControl>
        <wssuc:InputFormControl runat="server" LabelText="Database Name:">
          <Template_Control>
            <asp:TextBox ID="TxtDatabaseName" runat="server" CssClass="ms-input" Columns="40" MaxLength="128" />
          </Template_Control>
        </wssuc:InputFormControl>
      </Template_InputFormControls>
    </wssuc:InputFormSection>

    <wssuc:InputFormSection runat="server"
        Title="Logging Options"
        Description="Enable usage data collection immediately after provisioning.">
      <Template_InputFormControls>
        <wssuc:InputFormControl runat="server">
          <Template_Control>
            <asp:CheckBox ID="ChkEnableLogging" runat="server" Checked="true"
                Text="Enable usage data collection (SPUsageManager.LoggingEnabled)" />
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
