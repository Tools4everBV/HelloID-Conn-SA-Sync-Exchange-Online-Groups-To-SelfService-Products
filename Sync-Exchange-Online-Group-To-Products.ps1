#####################################################
# HelloID-Conn-SA-Sync-Exchange-Online-Groups-To-SelfService-Products
#
# Version: 3.0.5
#####################################################
$VerbosePreference = "SilentlyContinue"
$informationPreference = "Continue"
$WarningPreference = "Continue"

# Set TLS to accept TLS, TLS 1.1 and TLS 1.2
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls12

######################################################################################
# Connection Configuration - Set up connection credentials
######################################################################################
# HelloID API connection (required)
$helloIDPortalBaseUrl = $portalBaseUrl # When running from HelloID, set from default Global Variable
$helloIDPortalApiKey = $portalApiKey # When running from HelloID, set from default Global Variable
$helloIDPortalApiSecret = $portalApiSecret # When running from HelloID, set from default Global Variable

# Exchange Online connection (required)
# $EntraIdOrganization = "" # Set from Global Variable
# $EntraIdAppId = "" # Set from Global Variable
# $EntraIdCertificateBase64String = "" # Set from Global Variable
# $EntraIdCertificatePassword = "" # Set from Global Variable
######################################################################################

######################################################################################
# Script Behavior - Change only when testing/troubleshooting
######################################################################################
$dryRun = $false  # If $true, shows what would happen without making changes
$verboseLogging = $false  # If $true, logs every action (generates lots of log data)

# Test run settings - Limit operations per type (useful for testing)
# NOTE: All groups are retrieved for correct comparison, but operations are limited per type
$testRun = $true  # If $true, limits operations based on the max values below
$testRunMaxCreates = 1 # Maximum products to CREATE in test run (0 = no creates)
$testRunMaxUpdates = 1 # Maximum products to UPDATE in test run (0 = no updates)
$testRunMaxDeletes = 1 # Maximum products to DELETE in test run (0 = no deletes)
######################################################################################

######################################################################################
# Product Lifecycle - Safety thresholds and removal behavior
######################################################################################
# Create Threshold - Number of NEW products at which the run is blocked (blocked when count >= threshold)
# This is a safety limit to prevent accidental mass creation
# Set to $null for unlimited (not recommended)
$createThreshold = 10

# Update Threshold - Number of EXISTING products to update at which the run is blocked (blocked when count >= threshold)
# This is a safety limit to prevent accidental mass updates
# Set to $null for unlimited (not recommended)
# Note: Only applies when property updates, action updates, or access group updates are enabled
$updateThreshold = 10

# Remove Threshold - Number of products to disable/remove at which the run is blocked (blocked when count >= threshold)
# This is a critical safety limit to prevent accidental mass deletion/disabling
# Set to $null for unlimited (NOT RECOMMENDED - very dangerous)
$removeThreshold = 10

# Remove Behavior - What happens when a product no longer exists in the source system
# Options:
# - "None": Keep products even when they no longer exist in source (safest - requires manual cleanup)
# - "Disable": Disable products when they no longer exist (reversible - recommended)
# - "Remove": Permanently delete products when they no longer exist (IRREVERSIBLE - use with caution)
# 
# WARNING: "Remove" permanently deletes products and cannot be undone. All product history is lost.
#          Make sure you have backups and are certain before using this option.
$removeProductBehavior = "Remove"  # Options: "None", "Disable", "Remove"

# Remove Resource Owner Group when product is removed
# Only applies when $removeProductBehavior = "Remove" (not when "Disable")
# Only removes Local groups (synced groups from e.g. AD or Entra ID are never removed)
# WARNING: This permanently deletes the resource owner group along with the product
# - If $true: When a product is removed, its resource owner group is also deleted (recommended for "Calculated" mode)
# - If $false: Resource owner groups are preserved even when products are removed (requires manual cleanup)
# Recommendation: Set to $true for "Calculated" mode to avoid orphaned groups, $false for "Fixed" mode
$removeResourceOwnerGroupWithProduct = $true
######################################################################################

######################################################################################
# Source Data Selection - Which groups to sync
######################################################################################
# PowerShell commands to import (only change if needed)
$commands = @("Get-User", "Get-DistributionGroup")

# Group Properties to Retrieve
# REQUIRED: "Guid" (unique identifier) and "DisplayName" (used in product/group names)
# Common: Guid, DisplayName, PrimarySmtpAddress, Alias, ManagedBy, CustomAttribute1-15, etc.
# Full list: https://learn.microsoft.com/en-us/powershell/module/exchange/get-distributiongroup
$exchangeOnlineGroupPropertiesToRetrieve = @(
    "Guid" # REQUIRED: (unique identifier)
    "Id"
    "Identity"
    "Alias"
    "Name"
    "DisplayName"
    "PrimarySmtpAddress"
    "RecipientType"
    "RecipientTypeDetails"
)

# Filter which groups to sync (optional)
# Examples:
# - All groups: $null
# - By DisplayName: "DisplayName -like 'DistributionGroup*'"
# - By CustomAttribute: "CustomAttribute15 -eq 'HelloID'"
#   (Recommended: Use a CustomAttribute to control which groups are synced. This allows you to
#    dynamically add/remove groups from the sync without changing the script configuration.)
$exchangeOnlineGroupsFilter = $null
######################################################################################

######################################################################################
# Product Identification - Prefix and unique property
######################################################################################
# Product Identifier Prefix - Used in Code template, action scripts, and filtering
#
# IMPORTANT: HelloID normalizes all product codes by removing dashes and converting to UPPERCASE
# The prefix MUST match HelloID's normalized format for filtering/matching to work correctly
#
# REQUIREMENTS:
# - UPPERCASE only (no lowercase)
# - NO dashes (they're removed by HelloID anyway)
# - Maximum 8 characters (HelloID limit: 40 chars total, GUID without dashes: 32 chars)
$productIdentifierPrefix = "EXOGRP"

# Unique Property - Source object property used to uniquely identify objects
# Typically "GUID" - must match a property retrieved from the source system
# Examples: "GUID" (Exchange groups), "ObjectGuid" (AD groups), "Id" (Entra ID groups)
$sourceObjectUniqueProperty = "GUID"
######################################################################################

######################################################################################
# Product Configuration Function - Defines the complete structure and properties of products
######################################################################################
# This function generates the product configuration for a source object (group/AD group/Entra ID group)
# Configure all product properties here - this is called once per source object during sync
function New-HelloIDProductConfiguration {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $SourceObject,
        
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ProductIdentifierPrefix,
        
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$SourceObjectUniqueProperty
    )
    
    return @{
        # ===== IDENTIFICATION & NAMING =====
        # These properties define how products are identified and displayed
            
        # Source Identifier - Unique identifier for products managed by this sync
        # This is typically the same as the Code to create unique identifiers per source object
        # Uses direct PowerShell syntax with variables and source object properties
        # Result: "EXOGRP-12345678-1234-1234-1234-123456789012"
        SourceIdentifier           = "$ProductIdentifierPrefix-$($SourceObject.$SourceObjectUniqueProperty)"

        # Product Code - The unique identifier for each product in HelloID
        # This is automatically processed: dashes removed and converted to UPPERCASE
        # 
        # IMPORTANT NOTES:
        # - Dashes (-) are automatically removed from the final code by HelloID
        # - All characters are automatically converted to UPPERCASE by HelloID
        # - The $ProductIdentifierPrefix is used in action scripts to extract the source object identifier
        # - Action scripts use: [Guid]::New(($product.code.replace("$ProductIdentifierPrefix","")))
        # Result after processing: "EXOGRP12345678123412341234123456789012"
        Code                       = "$ProductIdentifierPrefix-$($SourceObject.$SourceObjectUniqueProperty)"

        # Product Name - The display name shown to users
        # Uses direct access to source object properties
        # Example: "Group Sales Team"
        Name                       = "Exchange Online Group $($SourceObject.DisplayName)"
            
        # Product Description - Detailed description shown to users
        # Can include any source object property in the description
        # Example: "Access to the Exchange Online group: sales@domain.com"
        Description                = "Access to the Exchange Online group: $($SourceObject.PrimarySmtpAddress)"
    
        # ===== VISIBILITY & ACCESS =====
        # Control who can see and request these products
    
        # Visibility - Who can see the product in the catalog
        # Options:
        # - "All": Everyone can see the product (most common)
        # - "ResourceOwnerAndManager": Only resource owners and managers can see it
        # - "ResourceOwner": Only resource owners can see it  
        # - "Disabled": Product is hidden from everyone (but still exists)
        Visibility                 = "Disabled"
    
        # Access Groups - Groups whose members can see AND request these products
        # Format: @("source/groupname", "source/groupname")
        # - Source can be "local" (HelloID groups) or any other source configured in HelloID
        # - Check your HelloID configuration to see available sources (e.g., "AzureAD", "ActiveDirectory", etc.)
        # - Use @("local/Users") to give all users access (true self-service)
        # - Use @() (empty array) to limit access to only resource owner/manager
        # - Use @("AzureAD/IT Department", "local/Administrators") for specific groups from multiple sources
        #
        # IMPORTANT: Each user with access to a product takes a HelloID license!
        # Best practice: Start with @("local/Users") for full self-service
        # Alternative: Use @() initially to limit visibility and control licensing costs
        AccessGroups               = @("Local/Users")
    
        # ===== REQUEST SETTINGS =====
        # How users can request these products
    
        # Request Comment - Whether users can/must provide comments when requesting
        # Options:
        # - "Optional": Users can optionally add a comment
        # - "Hidden": No comment field is shown
        # - "Required": Users must provide a comment to request
        RequestCommentOption       = "Optional"
    
        # Allow Multiple Requests - Can a user request the same product multiple times?
        # - $false: User can only have one instance of this product (recommended)
        # - $true: User can request and own multiple instances
        AllowMultipleRequests      = $false
    
        # ===== APPROVAL & WORKFLOW =====
        # Control how requests are approved
    
        # Approval Workflow ID - GUID of the approval workflow to use (optional)
        # How to find: Go to HelloID portal > Self Service > Approval Workflows > Click workflow
        # URL will show: .../approvalworkflow/edit?approvalWorkflowGuid=<THE-GUID-YOU-NEED>
        # 
        # Options:
        # - $null: Uses the default approval workflow configured in HelloID
        # - "12345678-1234-1234-1234-123456789abc": Uses specific workflow by GUID
        #
        # NOTE: Script cannot validate if workflow exists (no API available)
        #       Invalid GUIDs will cause products to use the default workflow
        #       Non-existent GUIDs will cause an error when creatiing products
        ApprovalWorkflowId         = $null
    
        # ===== APPEARANCE =====
        # Visual appearance of the product in HelloID
    
        # Icon Type Selection - Choose between Font Awesome icon or custom icon
        # - $true: Use Font Awesome icon (specify in FaIcon property below)
        # - $false: Use custom icon hash (specify in Icon property below)
        # Most organizations use Font Awesome icons ($true) as they're easier to configure
        UseFaIcon                  = $true
    
        # Font Awesome Icon - Icon shown with the product (only used if UseFaIcon = $true)
        # Specify WITHOUT 'fa-' prefix - it will be added automatically
        # Browse icons at: https://fontawesome.com/v5/search?m=free
        # Common examples: "address-book", "users", "envelope", "folder", "briefcase", "building"
        # Invalid icon names result in no icon being shown (no error occurs)
        FaIcon                     = "address-book"
    
        # Custom Icon Hash - Custom icon identifier (only used if UseFaIcon = $false)
        # This is a hash/GUID of a custom icon uploaded to HelloID
        # Example: "824D1F9AA5CCD3978535A6455B2186B5"
        # Leave as $null when using Font Awesome icons
        Icon                       = $null
    
        # ===== CATEGORY =====
        # Category for organizing products in the catalog
    
        # Category Name - Products are grouped by category in the catalog
        # This category will be validated when the script runs
        # If it doesn't exist and $createCategoryIfNotExists = $true, it will be created automatically
        # Example: "Exchange Online Groups", "Email", "Collaboration Tools"
        Category                   = "Exchange Online Groups"
    
        # ===== FORM =====
        # Optional dynamic form for collecting additional information during request
    
        # Dynamic Form ID - GUID of the form to attach to this product (optional)
        # How to find: Go to HelloID portal > Forms > Click form
        # URL will show: .../dynamicforms/editForm?dynamicFormGuid=<THE-GUID-YOU-NEED>
        #
        # Options:
        # - $null: No form attached - request goes directly to approval (recommended for simple products)
        # - "12345678-1234-1234-1234-123456789abc": Specific form by GUID
        #
        # Use forms when you need to collect additional information during request
        # Example: Ask for business justification, cost center, project code, etc.
        FormId                     = $null
    
        # ===== LIFECYCLE =====
        # Control what happens to products when users are disabled
    
        # Return On User Disable - Automatically return product when user account is disabled
        # - $true: Product is automatically returned when user is disabled (recommended for security)
        # - $false: Product remains active even when user is disabled
        ReturnOnUserDisable        = $true
    
        # ===== TIME LIMITS =====
        # Control whether products have time-based expiration
    
        # Has Time Limit - Whether products expire after a certain duration
        # - $false: Products remain active until manually returned (recommended)
        # - $true: Products automatically expire after OwnershipMaxDuration days
        HasTimeLimit               = $false
    
        # Manager Can Override Duration - Whether managers can change the expiration date
        # - $true: Managers can extend or shorten the product lifetime (recommended)
        # - $false: Duration is fixed and cannot be changed
        # Only applies when HasTimeLimit = $true
        ManagerCanOverrideDuration = $false
    
        # Limit Type - How the time limit is applied
        # Options:
        # - "Fixed": Product expires exactly at the specified duration
        # - "Maximum": Duration is the maximum allowed, can be shorter
        # Only applies when HasTimeLimit = $true
        LimitType                  = "Maximum"
    
        # Ownership Max Duration - Maximum number of seconds a product can be owned
        # Only applies when HasTimeLimit = $true
        # Common values: 7776000 (90 days), 31536000 (365 days), 315360000 (10 years)
        OwnershipMaxDuration       = 31536000
    
        # ===== AGENT POOL =====
        # Which HelloID agent pool executes the product actions
    
        # Agent Pool - Name of the agent pool to use for executing actions
        # Options:
        # - $null or "Default": Use the default agent pool (recommended for most scenarios)
        # - "MyAgentPool": Use a specific agent pool by name
        # NOTE: If the specified agent pool doesn't exist, product creation will fail
        AgentPool                  = $null  # Use default agent pool
    
        # ===== PRICING =====
        # Show pricing information for products (optional - typically not used)
    
        # Show Price - Whether to display price information in the product catalog
        # - $false: No price shown (recommended - most organizations don't use this)
        # - $true: Price is displayed to users
        ShowPrice                  = $false
    
        # Price - The price to display (only shown if ShowPrice = $true)
        # Can be any numeric value, currency formatting is done by HelloID
        Price                      = $null
    
        # ===== RISK ASSESSMENT =====
        # Assign risk factors to products (optional - typically not used)
    
        # Has Risk Factor - Whether this product has an associated risk level
        # - $false: No risk factor shown (recommended - most organizations don't use this)
        # - $true: Risk factor is displayed and can be used for reporting/approval workflows
        HasRiskFactor              = $false
    
        # Risk Factor - Numeric risk level (only used if HasRiskFactor = $true)
        # Higher numbers = higher risk. Scale is defined by your organization.
        # Example: 1 = Low risk, 5 = Medium risk, 10 = High risk
        RiskFactor                 = 1
    
        # ===== LIMITS =====
        # Control the total number of times this product can be assigned
    
        # Max Count - Maximum total instances of this product across ALL users
        # This limits the TOTAL number of times the product can be assigned, not per user.
        #
        # Options:
        # - $null: Unlimited - product can be assigned as many times as needed
        # - any integer, e.g. 10: Product can only be assigned 10 times in total (across all users)
        MaxCount                   = $null
       
        # ===== PRODUCT ACTIONS DEFINITION =====
        # Define all product actions that will be executed during the product lifecycle
        # 
        # IMPORTANT: The action script variables referenced below (e.g., $addFullAccessPermissionScript)
        #            MUST be defined in the #region HelloId_Actions_Variables section of this script.
        #            The actual script content is kept there to avoid cluttering this configuration function.
        onRequest                  = @(
            # Example: Add actions that should run when product is requested (before approval)
            # [PSCustomObject]@{
            #     name               = "ActionName"
            #     scriptVariableName = "actionScriptVariableName" # use variable name as string reference to avoid cluttering configuration with script content
            #     runInCloud         = $false
            #     agentPoolName      = "" # If left empty, uses default agent pool
            # }
        )
        
        onApprove                  = @(
            # Group Membership - Grant membership to group
            [PSCustomObject]@{
                name               = "Grant-PermissionToDistributionGroup"
                scriptVariableName = "addExchangeOnlineUserToExchangeOnlineGroupScript" # use variable name as string reference to avoid cluttering configuration with script content
                runInCloud         = $false
                agentPoolName      = "" # If left empty, uses default agent pool
            }
        )
        
        onDeny                     = @(
            # Example: Add actions that should run when product request is denied
            # [PSCustomObject]@{
            #     name               = "ActionName"
            #     scriptVariableName = "actionScriptVariableName" # use variable name as string reference to avoid cluttering configuration with script content
            #     runInCloud         = $false
            #     agentPoolName      = "" # If left empty, uses default agent pool
            # }
        )
        
        onReturn                   = @(
            # Group Membership - Revoke membership from group
            [PSCustomObject]@{
                name               = "Revoke-PermissionFromDistributionGroup"
                scriptVariableName = "removeExchangeOnlineUserFromExchangeOnlineGroupScript" # use variable name as string reference to avoid cluttering configuration with script content
                runInCloud         = $false
                agentPoolName      = "" # If left empty, uses default agent pool
            }
        )
        
        onWithdrawn                = @(
            # Example: Add actions that should run when product request is withdrawn
            # [PSCustomObject]@{
            #     name               = "ActionName"
            #     scriptVariableName = "actionScriptVariableName" # use variable name as string reference to avoid cluttering configuration with script content
            #     runInCloud         = $false
            #     agentPoolName      = "" # If left empty, uses default agent pool
            # }
        )

        # NOTE: The following are NOT configured here because they have their own complex logic:
        # - Resource Owner (see "Resource Owner Configuration" section below) - calculated per source object or fixed
    }
}
######################################################################################
$createCategoryIfNotExists = $true  # If $true, creates the category automatically if not found

# Category properties (only used when creating new category)
$categoryIsEnabled = $true  # If $true, category is enabled and visible to users
$categoryUseFaIcon = $true  # If $true, uses Font Awesome icon; if $false, uses custom icon hash
# Specify WITHOUT 'fa-' prefix - it will be added automatically
# Browse icons at: https://fontawesome.com/v5/search?m=free
# Common examples: "address-book", "users", "envelope", "folder", "briefcase", "building"
$categoryFaIcon = "address-book"  # Font Awesome icon name (e.g., "address-book", "users")
$categoryIcon = $null  # Custom icon hash (e.g., "824D1F9AA5CCD3978535A6455B2186B5") or $null
######################################################################################

######################################################################################
# Resource Owner Configuration - Who manages these products
######################################################################################
# Choose resource owner mode: "Fixed" or "Calculated"
# - Fixed: Same resource owner group for all products
# - Calculated: Unique resource owner group per product (based on source object display name)
$resourceOwnerMode = "Calculated"

# Used when $resourceOwnerMode = "Fixed"
$productResourceOwner = "Local/__HelloID_Administrators"

# Used when $resourceOwnerMode = "Calculated"
# Result: $calculatedResourceOwnerGroupSource/$calculatedResourceOwnerGroupPrefix + sourceObject.DisplayName + $calculatedResourceOwnerGroupSuffix
# Example: "Local/Sales Resource Owner" for source object "Sales"
$calculatedResourceOwnerGroupSource = "Local"  # "AzureAD" or "Local"
$calculatedResourceOwnerGroupPrefix = ""  # Optional
$calculatedResourceOwnerGroupSuffix = " Resource Owner"  # At least prefix OR suffix required
######################################################################################

######################################################################################
# Update Behavior - When to update existing products
######################################################################################
# IMPORTANT: Only enable when you need to keep product properties synchronized with the source system
# - Setting this to $true has PERFORMANCE IMPACT - every sync run will compare and update properties
# - Properties listed in $productPropertiesToUpdate cannot be manually changed (they get overwritten)
# - Best practice: Only enable if you need continuous synchronization of specific properties (e.g., names)
# - Alternative: Keep $false and update products manually when needed
$overwriteExistingProduct = $true

# Which product properties to update (if empty, no properties are updated - only actions if enabled below)
# IMPORTANT:
# - This setting only controls which product properties (name, description, etc.) should be updated
# - Product action lifecycle properties (onApprove, onReturn, etc.) CANNOT be defined here
# - Access groups are managed separately via $accessGroupUpdateBehavior below
# Add any properties you want to update - see API docs: https://tools4ever.stoplight.io/docs/helloid/ev3qn3p1nirbd-add-or-update-a-product
$productPropertiesToUpdate = @(
    "name"
    # "description"
    # "approvalWorkflow"
    # "visibility"
    # "requestComment"
    # "allowMultipleRequests"
    # "returnOnUserDisable"
    # "resourceOwnerGroup"
)

# Update Resource Owner Group when product name changes
# Only applies when $resourceOwnerMode = "Calculated"
# - If $true: Resource owner groups are renamed when source object names change
#   Example: "Sales Resource Owner" becomes "Sales Team Resource Owner" when source object is renamed
# - If $false: Resource owner group names remain unchanged even when source object names change
# Recommendation: Set to $true for continuous name synchronization, $false if names should be managed manually
$updateResourceOwnerGroupOnNameChange = $true

# Access Group Update Behavior - Controls whether/how to update access groups on existing products
# Access groups are managed via separate API calls (not part of product properties)
# - "None"    : Don't update access groups on existing products (default - safest option)
# - "Add"     : Add configured groups to existing groups (keeps existing + adds new)
# - "Replace" : Replace all existing groups with configured groups (removes existing)
# WARNING: "Replace" removes all existing access groups from the product - use with caution
$accessGroupUpdateBehavior = "None"  # Options: "None", "Add", "Replace"

# Set $true only when you've changed action scripts and want to update them
# WARNING: Overwriting actions is IRREVERSIBLE - original action scripts cannot be recovered
#          Make sure you have a backup of the original scripts before enabling this
$overwriteExistingProductAction = $false

# Set $true to add new actions to existing products (without overwriting existing ones)
$addMissingProductAction = $false

# Set $true to remove actions from existing products that are NOT in $actionsToUpdate
# WARNING: Removing actions is IRREVERSIBLE - deleted action scripts cannot be recovered
#          Only enable this when you intentionally want to clean up old/unused actions
#          Actions will be permanently deleted from products
#          Make sure you have a backup of the original scripts before enabling this
$removeUnconfiguredActions = $false

# Which actions to update - only specify action NAMES here, not the action scripts themselves
# The actual action scripts/content are defined in the #region HelloId_Actions_Variables section below
# Matching logic: If an action name listed here matches an existing action in HelloID, it gets updated
#                 If the name doesn't match any existing action, a new action is added
$actionsToUpdate = @{
    onApprove = @(
        "Grant-PermissionToDistributionGroup"
    )
    onReturn  = @(
        "Revoke-PermissionToDistributionGroup"
    )
    # onRequest = @()
    # onDeny = @()
    # onWithdrawn = @()
}
######################################################################################

#region HelloId_Actions_Variables
#region Add Exchange Online user to Group
<# First use a double-quoted here-string, where variables are replaced by their values here string (to be able to use a variable) #>
$addExchangeOnlineUserToExchangeOnlineGroupScript = @"
`$group = [Guid]::New((`$product.code.replace("$productIdentifierPrefix","")))

"@
<# Then use a single-quoted here-string, where variables are interpreted literally and reproduced exactly #> 
$addExchangeOnlineUserToExchangeOnlineGroupScript = $addExchangeOnlineUserToExchangeOnlineGroupScript + @'
$User = $requestedFor.userName

# Exchange Online Connection Configuration
# $EntraIdOrganization = "" # Set from Global Variable
# $EntraIdAppId = "" # Set from Global Variable
# $EntraIdCertificateBase64String = "" # Set from Global Variable
# $EntraIdCertificatePassword = "" # Set from Global Variable

# PowerShell commands to import
$commands = @(
    "Get-User"
    , "Get-DistributionGroup"
    , "Add-DistributionGroupMember"
)

# Set TLS to accept TLS, TLS 1.1 and TLS 1.2
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls12

# Set debug logging
$VerbosePreference = "SilentlyContinue"
$InformationPreference = "Continue"
$WarningPreference = "Continue"

#region functions
function Get-MSEntraCertificate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificateBase64String,
        
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificatePassword
    )
    try {
        $rawCertificate = [system.convert]::FromBase64String($CertificateBase64String)
        $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($rawCertificate, $CertificatePassword, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
        Write-Output $certificate
    }
    catch {
        $PSCmdlet.ThrowTerminatingError($_)
    }
}
#endregion functions

try {
    # Import module
    $actionMessage = "importing module [ExchangeOnlineManagement]"
        
    $importModuleSplatParams = @{
        Name        = "ExchangeOnlineManagement"
        Cmdlet      = $commands
        Verbose     = $false
        ErrorAction = "Stop"
    }

    $null = Import-Module @importModuleSplatParams

    Write-Verbose "Imported module [ExchangeOnlineManagement]"

    # Convert base64 certificate string to certificate object
    $actionMessage = "converting base64 certificate string to certificate object"

    $certificate = Get-MSEntraCertificate -CertificateBase64String $EntraIdCertificateBase64String -CertificatePassword $EntraIdCertificatePassword

    Write-Verbose "Converted base64 certificate string to certificate object"

    # Connect to Microsoft Exchange Online
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/connect-exchangeonline?view=exchange-ps
    $actionMessage = "connecting to Microsoft Exchange Online"

    $createExchangeSessionSplatParams = @{
        Organization          = $EntraIdOrganization
        AppID                 = $EntraIdAppId
        Certificate           = $certificate
        CommandName           = $commands
        ShowBanner            = $false
        ShowProgress          = $false
        TrackPerformance      = $false
        SkipLoadingCmdletHelp = $true
        SkipLoadingFormatData = $true
        ErrorAction           = "Stop"
    }

    $null = Connect-ExchangeOnline @createExchangeSessionSplatParams

    # Query Exchange user (to use object in further actions)
    # More information about the cmdlet and the supported parameters: https://learn.microsoft.com/en-us/powershell/module/exchange/get-user?view=exchange-ps
    $actionMessage = "querying user with userprincipalname [$User]"
    $queryExchangeUserSplatParams = @{
        Identity    = "$User"
        ErrorAction = "Stop" # Makes sure the action enters the catch when an error occurs
    }

    $exchangeUser = Get-User @queryExchangeUserSplatParams
    Write-Information "Successfully queried Exchange user [$($queryExchangeUserSplatParams.Identity)]. DisplayName: [$($exchangeUser.DisplayName)], Guid: [$($exchangeUser.guid)], Identity: [$($exchangeUser.Identity)]"

    # Query Exchange group (to use object in further actions)
    # More information about the cmdlet and the supported parameters: https://learn.microsoft.com/en-us/powershell/module/exchange/get-group?view=exchange-ps
    $actionMessage = "querying group with guid [$group]"
    $queryexchangeDistributionGroupSplatParams = @{
        Identity    = "$group"
        ErrorAction = "Stop" # Makes sure the action enters the catch when an error occurs
    }

    $exchangeGroup = Get-DistributionGroup @queryexchangeDistributionGroupSplatParams
    Write-Information "Successfully queried Exchange group [$($queryexchangeDistributionGroupSplatParams.Identity)]. DisplayName: [$($exchangeGroup.DisplayName)], Guid: [$($exchangeGroup.guid)], Identity: [$($exchangeGroup.Identity)]"

    # Add Exchange Online user to Exchange Online group
    # Microsoft docs: https://learn.microsoft.com/en-us/powershell/module/exchange/add-distributiongroupmember?view=exchange-ps
    $actionMessage = "adding Exchange Online user [$($exchangeUser.DisplayName) ($($exchangeUser.Guid))] to Exchange Online group [$($exchangeGroup.DisplayName) ($($exchangeGroup.Guid))]"
    $addExchangeOnlineUserToGroupSplatParams = @{
        Identity                        = $exchangeGroup.guid
        Member                          = $exchangeUser.guid
        BypassSecurityGroupManagerCheck = $true
        Confirm                         = $false
        Verbose                         = $false
        ErrorAction                     = "Stop"
    }
    $addExchangeOnlineUserToGroup = Add-DistributionGroupMember @addExchangeOnlineUserToGroupSplatParams
    
    # Send auditlog to HelloID
    $Log = @{
        Action            = "GrantMembership" # optional. ENUM (undefined = default) 
        System            = "ExchangeOnline" # optional (free format text) 
        Message           = "Successfully added Exchange Online user [$($exchangeUser.DisplayName) ($($exchangeUser.Guid))] to Exchange Online group [$($exchangeGroup.DisplayName) ($($exchangeGroup.Guid))]" # required (free format text) 
        IsError           = $false # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
        TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
        TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
    }
    Write-Information -Tags "Audit" -MessageData $log
}
catch {
    $ex = $PSItem
    if (-not [string]::IsNullOrEmpty($ex.Exception.Data.RemoteException.Message)) {
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Data.RemoteException.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Data.RemoteException.Message)"
    }
    else {
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }
    if ($errorMessage -like "*Microsoft.Exchange.Management.Tasks.MemberAlreadyExistsException*") {
        $Log = @{
            Action            = "GrantMembership" # optional. ENUM (undefined = default) 
            System            = "ExchangeOnline" # optional (free format text) 
            Message           = "Skipped $($actionMessage). Reason: User is already a member."
            IsError           = $false # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
            TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
            TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
        }
    
        Write-Information -Tags "Audit" -MessageData $log
    } 
    else {
        $Log = @{
            Action            = "GrantMembership" # optional. ENUM (undefined = default) 
            System            = "ExchangeOnline" # optional (free format text) 
            Message           = $errorMessage # required (free format text) 
            IsError           = $true # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
            TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
            TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
        }
        
        Write-Information -Tags "Audit" -MessageData $log
        Write-Warning $warningMessage
        Write-Error $errorMessage
    }
}
finally {
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/disconnect-exchangeonline?view=exchange-ps
    $deleteExchangeSessionSplatParams = @{
        Confirm     = $false
        ErrorAction = "Stop"
    }
    $null = Disconnect-ExchangeOnline @deleteExchangeSessionSplatParams
}
'@
#endregion Add Exchange Online user to Group

#region Remove Exchange Online user from Group
<# First use a double-quoted here-string, where variables are replaced by their values here string (to be able to use a variable) #>
$removeExchangeOnlineUserFromExchangeOnlineGroupScript = @"
`$group = [Guid]::New((`$product.code.replace("$productIdentifierPrefix","")))

"@
<# Then use a single-quoted here-string, where variables are interpreted literally and reproduced exactly #> 
$removeExchangeOnlineUserFromExchangeOnlineGroupScript = $removeExchangeOnlineUserFromExchangeOnlineGroupScript + @'
$User = $requestedFor.userName

# Exchange Online Connection Configuration
# $EntraIdOrganization = "" # Set from Global Variable
# $EntraIdAppId = "" # Set from Global Variable
# $EntraIdCertificateBase64String = "" # Set from Global Variable
# $EntraIdCertificatePassword = "" # Set from Global Variable

# PowerShell commands to import
$commands = @(
    "Get-User"
    , "Get-DistributionGroup"
    , "Remove-DistributionGroupMember"
)

# Set TLS to accept TLS, TLS 1.1 and TLS 1.2
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls12

# Set debug logging
$VerbosePreference = "SilentlyContinue"
$InformationPreference = "Continue"
$WarningPreference = "Continue"

#region functions
function Get-MSEntraCertificate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificateBase64String,
        
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificatePassword
    )
    try {
        $rawCertificate = [system.convert]::FromBase64String($CertificateBase64String)
        $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($rawCertificate, $CertificatePassword, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
        Write-Output $certificate
    }
    catch {
        $PSCmdlet.ThrowTerminatingError($_)
    }
}
#endregion functions

try {
    # Import module
    $actionMessage = "importing module [ExchangeOnlineManagement]"
        
    $importModuleSplatParams = @{
        Name        = "ExchangeOnlineManagement"
        Cmdlet      = $commands
        Verbose     = $false
        ErrorAction = "Stop"
    }

    $null = Import-Module @importModuleSplatParams

    Write-Verbose "Imported module [ExchangeOnlineManagement]"

    # Convert base64 certificate string to certificate object
    $actionMessage = "converting base64 certificate string to certificate object"

    $certificate = Get-MSEntraCertificate -CertificateBase64String $EntraIdCertificateBase64String -CertificatePassword $EntraIdCertificatePassword

    Write-Verbose "Converted base64 certificate string to certificate object"

    # Connect to Microsoft Exchange Online
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/connect-exchangeonline?view=exchange-ps
    $actionMessage = "connecting to Microsoft Exchange Online"

    $createExchangeSessionSplatParams = @{
        Organization          = $EntraIdOrganization
        AppID                 = $EntraIdAppId
        Certificate           = $certificate
        CommandName           = $commands
        ShowBanner            = $false
        ShowProgress          = $false
        TrackPerformance      = $false
        SkipLoadingCmdletHelp = $true
        SkipLoadingFormatData = $true
        ErrorAction           = "Stop"
    }

    $null = Connect-ExchangeOnline @createExchangeSessionSplatParams

    # Query Exchange user (to use object in further actions)
    # More information about the cmdlet and the supported parameters: https://learn.microsoft.com/en-us/powershell/module/exchange/get-user?view=exchange-ps
    $actionMessage = "querying user with userprincipalname [$User]"
    $queryExchangeUserSplatParams = @{
        Identity    = "$User"
        ErrorAction = "Stop" # Makes sure the action enters the catch when an error occurs
    }

    $exchangeUser = Get-User @queryExchangeUserSplatParams
    Write-Information "Successfully queried Exchange user [$($queryExchangeUserSplatParams.Identity)]. DisplayName: [$($exchangeUser.DisplayName)], Guid: [$($exchangeUser.guid)], Identity: [$($exchangeUser.Identity)]"

    # Query Exchange group (to use object in further actions)
    # More information about the cmdlet and the supported parameters: https://learn.microsoft.com/en-us/powershell/module/exchange/get-group?view=exchange-ps
    $actionMessage = "querying group with guid [$group]"
    $queryexchangeDistributionGroupSplatParams = @{
        Identity    = "$group"
        ErrorAction = "Stop" # Makes sure the action enters the catch when an error occurs
    }

    $exchangeGroup = Get-DistributionGroup @queryexchangeDistributionGroupSplatParams
    Write-Information "Successfully queried Exchange group [$($queryexchangeDistributionGroupSplatParams.Identity)]. DisplayName: [$($exchangeGroup.DisplayName)], Guid: [$($exchangeGroup.guid)], Identity: [$($exchangeGroup.Identity)]"

    # Remove Exchange Online user from Exchange Online group
    # Microsoft docs: https://learn.microsoft.com/en-us/powershell/module/exchange/remove-distributiongroupmember?view=exchange-ps
    $actionMessage = "removing Exchange Online user [$($exchangeUser.DisplayName) ($($exchangeUser.Guid))] from Exchange Online group [$($exchangeGroup.DisplayName) ($($exchangeGroup.Guid))]"
    $removeExchangeOnlineUserFromGroupSplatParams = @{
        Identity                        = $exchangeGroup.guid
        Member                          = $exchangeUser.guid
        BypassSecurityGroupManagerCheck = $true
        Confirm                         = $false
        Verbose                         = $false
        ErrorAction                     = "Stop"
    } 
    $removeExchangeOnlineUserFromGroup = Remove-DistributionGroupMember @removeExchangeOnlineUserFromGroupSplatParams

    # Send auditlog to HelloID
    $Log = @{
        Action            = "RevokeMembership" # optional. ENUM (undefined = default) 
        System            = "Exchange" # optional (free format text) 
        Message           = "Successfully removed Exchange Online user [$($exchangeUser.DisplayName) ($($exchangeUser.Guid))] from Exchange Online group [$($exchangeGroup.DisplayName) ($($exchangeGroup.Guid))]" # required (free format text) 
        IsError           = $false # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
        TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
        TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
    }
    Write-Information -Tags "Audit" -MessageData $log
}
catch {
    $ex = $PSItem
    if (-not [string]::IsNullOrEmpty($ex.Exception.Data.RemoteException.Message)) {
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Data.RemoteException.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Data.RemoteException.Message)"
    }
    else {
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }

    if ($errorMessage -like "*Microsoft.Exchange.Management.Tasks.MemberNotFoundException*") {
        $Log = @{
            Action            = "RevokeMembership" # optional. ENUM (undefined = default) 
            System            = "ExchangeOnline" # optional (free format text) 
            Message           = "Skipped $($actionMessage). Reason: User is already no longer a member."
            IsError           = $false # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
            TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
            TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
        }
    
        Write-Information -Tags "Audit" -MessageData $log
    }
    elseif ($errorMessage -like "*Microsoft.Exchange.Configuration.Tasks.ManagementObjectNotFoundException*") {
        $Log = @{
            Action            = "RevokeMembership" # optional. ENUM (undefined = default) 
            System            = "ExchangeOnline" # optional (free format text) 
            Message           = "Skipped $($actionMessage). Reason: Group no longer exists."
            IsError           = $false # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
            TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
            TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
        }
    
        Write-Information -Tags "Audit" -MessageData $log
    } 
    else {
        $Log = @{
            Action            = "RevokeMembership" # optional. ENUM (undefined = default) 
            System            = "ExchangeOnline" # optional (free format text) 
            Message           = $errorMessage # required (free format text) 
            IsError           = $true # optional. Elastic reporting purposes only. (default = $false. $true = Executed action returned an error) 
            TargetDisplayName = $exchangeUser.DisplayName # optional (free format text)
            TargetIdentifier  = $([string]$exchangeUser.Guid) # optional (free format text)
        }
        
        Write-Information -Tags "Audit" -MessageData $log
        Write-Warning $warningMessage
        Write-Error $errorMessage
    }
}
finally {
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/disconnect-exchangeonline?view=exchange-ps
    $deleteExchangeSessionSplatParams = @{
        Confirm     = $false
        ErrorAction = "Stop"
    }
    $null = Disconnect-ExchangeOnline @deleteExchangeSessionSplatParams
}
'@
#endregion Remove Exchange Online user from Group
#endregion HelloId_Actions_Variables

#region functions
function Write-StatusMessage {
    <#
    .SYNOPSIS
    Writes a status message to the appropriate logging system.
    
    .DESCRIPTION
    When running locally: Uses native PowerShell cmdlets (Write-Information, Write-Warning, Write-Error)
    When running in HelloID: Uses HelloID's native Hid-Write-Status function
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Message,

        [Parameter(Mandatory = $true)]
        [String]
        $Event
    )
    
    if ($null -eq $portalBaseUrl) {
        # Running locally - use native PowerShell cmdlets
        switch ($Event) {
            "Information" { Write-Information ($Message) -InformationAction Continue }
            "Warning" { Write-Warning ($Message) -WarningAction Continue }
            "Success" { Write-Information ($Message) -InformationAction Continue }
            "Error" { Write-Error ($Message) -ErrorAction Continue }
            "Critical" { Write-Error ($Message) -ErrorAction Continue }
            "Failed" { Write-Error ($Message) -ErrorAction Continue }
        }
    }
    else {
        # Running in HelloID - use native HelloID function
        Hid-Write-Status -Message $Message -Event $Event
    }
}

function Write-SummaryMessage {
    <#
    .SYNOPSIS
    Writes a summary message to the appropriate logging system.
    
    .DESCRIPTION
    When running locally: Uses native PowerShell cmdlets (Write-Information, Write-Warning, Write-Error)
    When running in HelloID: Uses HelloID's native Hid-Write-Summary function
    #>
    [cmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Message,

        [Parameter(Mandatory = $true)]
        [String]
        $Event
    )
    
    if ($null -eq $portalBaseUrl) {
        # Running locally - use native PowerShell cmdlets
        switch ($Event) {
            "Information" { Write-Information ($Message) -InformationAction Continue }
            "Warning" { Write-Warning ($Message) -WarningAction Continue }
            "Success" { Write-Information ($Message) -InformationAction Continue }
            "Error" { Write-Error ($Message) -ErrorAction Continue }
            "Critical" { Write-Error ($Message) -ErrorAction Continue }
            "Failed" { Write-Error ($Message) -ErrorAction Continue }
        }
    }
    else {
        # Running in HelloID - use native HelloID function
        Hid-Write-Summary -Message $Message -Event $Event
    }
}

function Resolve-HelloIDError {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [object]
        $ErrorObject
    )
    process {
        $httpErrorObj = [PSCustomObject]@{
            ScriptLineNumber = $ErrorObject.InvocationInfo.ScriptLineNumber
            Line             = $ErrorObject.InvocationInfo.Line
            ErrorDetails     = $ErrorObject.Exception.Message
            FriendlyMessage  = $ErrorObject.Exception.Message
        }
        if (-not [string]::IsNullOrEmpty($ErrorObject.ErrorDetails.Message)) {
            $httpErrorObj.ErrorDetails = $ErrorObject.ErrorDetails.Message
        }
        elseif ($ErrorObject.Exception.GetType().FullName -eq "System.Net.WebException") {
            if ($null -ne $ErrorObject.Exception.Response) {
                $streamReaderResponse = [System.IO.StreamReader]::new($ErrorObject.Exception.Response.GetResponseStream()).ReadToEnd()
                if (-not [string]::IsNullOrEmpty($streamReaderResponse)) {
                    $httpErrorObj.ErrorDetails = $streamReaderResponse
                }
            }
        }
        try {
            $errorDetailsObject = ($httpErrorObj.ErrorDetails | ConvertFrom-Json)
            # error message can be either in [resultMsg] or [message] or [textResult] or [error]
            if ([bool]($errorDetailsObject.PSobject.Properties.name -eq "resultMsg")) {
                $httpErrorObj.FriendlyMessage = $errorDetailsObject.resultMsg
            }
            elseif ([bool]($errorDetailsObject.PSobject.Properties.name -eq "message")) {
                $httpErrorObj.FriendlyMessage = $errorDetailsObject.message
            }
            elseif ([bool]($errorDetailsObject.PSobject.Properties.name -eq "textResult")) {
                $httpErrorObj.FriendlyMessage = $errorDetailsObject.textResult
            }
            elseif ([bool]($errorDetailsObject.PSobject.Properties.name -eq "error")) {
                $httpErrorObj.FriendlyMessage = $errorDetailsObject.error
            }
            else {
                $httpErrorObj.FriendlyMessage = $httpErrorObj.ErrorDetails # Temporarily assignment
            }
        }
        catch {
            $httpErrorObj.FriendlyMessage = $httpErrorObj.ErrorDetails
        }
        Write-Output $httpErrorObj
    }
}

function Resolve-ExchangeOnlineError {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [object]
        $ErrorObject
    )
    process {
        $httpErrorObj = [PSCustomObject]@{
            ScriptLineNumber = $ErrorObject.InvocationInfo.ScriptLineNumber
            Line             = $ErrorObject.InvocationInfo.Line
            ErrorDetails     = $ErrorObject.Exception.Message
            FriendlyMessage  = $ErrorObject.Exception.Message
        }
        if (-not [string]::IsNullOrEmpty($ErrorObject.ErrorDetails.Message)) {
            $httpErrorObj.ErrorDetails = $ErrorObject.ErrorDetails.Message
        }
        elseif ($ErrorObject.Exception.GetType().FullName -eq 'System.Net.WebException') {
            if ($null -ne $ErrorObject.Exception.Response) {
                $streamReaderResponse = [System.IO.StreamReader]::new($ErrorObject.Exception.Response.GetResponseStream()).ReadToEnd()
                if (-not [string]::IsNullOrEmpty($streamReaderResponse)) {
                    $httpErrorObj.ErrorDetails = $streamReaderResponse
                }
            }
        }
        try {
            $errorObjectConverted = $ErrorObject | ConvertFrom-Json -ErrorAction Stop

            if ($null -ne $errorObjectConverted.error_description) {
                $httpErrorObj.FriendlyMessage = $errorObjectConverted.error_description
            }
            elseif ($null -ne $errorObjectConverted.error) {
                if ($null -ne $errorObjectConverted.error.message) {
                    $httpErrorObj.FriendlyMessage = $errorObjectConverted.error.message
                    if ($null -ne $errorObjectConverted.error.code) { 
                        $httpErrorObj.FriendlyMessage = $httpErrorObj.FriendlyMessage + " Error code: $($errorObjectConverted.error.code)"
                    }
                }
                else {
                    $httpErrorObj.FriendlyMessage = $errorObjectConverted.error
                }
            }
            else {
                $httpErrorObj.FriendlyMessage = $ErrorObject
            }
        }
        catch {
            $httpErrorObj.FriendlyMessage = $httpErrorObj.ErrorDetails
        }
        Write-Output $httpErrorObj
    }
}

function Get-ResourceOwnerGroupName {
    <#
    .SYNOPSIS
    Calculates the resource owner group name based on source object display name and configuration.
    
    .DESCRIPTION
    Helper function to eliminate code duplication for resource owner group name calculation.
    Returns the full group name with source prefix (e.g., "Local/Sales Resource Owner").
    
    .PARAMETER SourceObjectDisplayName
    The display name of the source object to use in the group name.
    
    .PARAMETER IncludeSourcePrefix
    If true, includes the source prefix (e.g., "Local/") in the returned name.
    If false, returns only the group name without source prefix (for API calls).
    #>
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$SourceObjectDisplayName,
        
        [Parameter(Mandatory = $false)]
        [bool]$IncludeSourcePrefix = $true
    )
    
    process {
        # Calculate group name based on configuration
        if (-not[string]::IsNullOrEmpty($calculatedResourceOwnerGroupPrefix) -or -not[string]::IsNullOrEmpty($calculatedResourceOwnerGroupSuffix)) {
            $groupName = "$($calculatedResourceOwnerGroupPrefix)" + "$($SourceObjectDisplayName)" + "$($calculatedResourceOwnerGroupSuffix)"
        }
        else {
            # Fallback if no prefix/suffix configured (should not happen due to validation)
            $groupName = "$($SourceObjectDisplayName) Resource Owners"
        }
        
        if ($IncludeSourcePrefix) {
            return "$($calculatedResourceOwnerGroupSource)/$groupName"
        }
        else {
            return $groupName
        }
    }
}

function Invoke-HelloIDRestMethod {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $Method,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $Uri,

        [object]
        $Body,

        [string]
        $ContentType = "application/json",

        [Parameter(Mandatory)]
        [System.Collections.IDictionary]
        $Headers,

        [Parameter()]
        [Boolean]
        $UsePaging = $false,

        [Parameter()]
        [Int]
        $Skip = 0,

        [Parameter()]
        [Int]
        $Take = 1000
    )

    process {
        try {
            $splatParams = @{
                Uri             = $Uri
                Headers         = $Headers
                Method          = $Method
                ContentType     = $ContentType
                UseBasicParsing = $true
                Verbose         = $false
                ErrorAction     = "Stop"
            }

            if ($Body) {
                $splatParams["Body"] = ([System.Text.Encoding]::UTF8.GetBytes($Body))
            }

            if ($UsePaging -eq $true) {
                $result = [System.Collections.ArrayList]@()
                $startUri = $splatParams.Uri
                do {
                    # Determine separator based on whether URI already contains query parameters
                    $separator = if ($startUri -match '\?') { '&' } else { '?' }
                    $splatParams["Uri"] = $startUri + "$($separator)take=$($take)&skip=$($skip)"
                    $response = (Invoke-RestMethod @splatParams)
                    if ([bool]($response.PSobject.Properties.name -eq "data")) {
                        $response = $response.data
                    }
                    if ($response -is [array]) {
                        [void]$result.AddRange($response)
                    }
                    else {
                        [void]$result.Add($response)
                    }
        
                    $skip += $take
                } while (($response | Measure-Object).Count -eq $take)
            }
            else {
                $result = Invoke-RestMethod @splatParams
            }

            Write-Output $result
        }
        catch {
            throw $_
        }
    }
}

function Get-MSEntraCertificate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificateBase64String,
        
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]
        $CertificatePassword
    )
    try {
        $rawCertificate = [system.convert]::FromBase64String($CertificateBase64String)
        $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($rawCertificate, $CertificatePassword, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
        Write-Output $certificate
    }
    catch {
        $PSCmdlet.ThrowTerminatingError($_)
    }
}
#endregion functions

#region script
Write-StatusMessage -Event Information -Message "Starting synchronization of Exchange Online Groups to HelloID Self service Products"

# Validate Calculated mode configuration
if ($resourceOwnerMode -eq "Calculated") {
    if ([string]::IsNullOrEmpty($calculatedResourceOwnerGroupPrefix) -and [string]::IsNullOrEmpty($calculatedResourceOwnerGroupSuffix)) {
        Write-SummaryMessage -Event "Failed" -Message "Configuration error: When using resourceOwnerMode 'Calculated', at least one of calculatedResourceOwnerGroupPrefix or calculatedResourceOwnerGroupSuffix must be configured. Both cannot be empty."
        exit
    }
}

# Exchange Online actions
try {
    Write-StatusMessage -Event Information -Message "------[Exchange Online]-----------"

    # Import module
    $actionMessage = "importing module [ExchangeOnlineManagement]"
    
    $importModuleSplatParams = @{
        Name        = "ExchangeOnlineManagement"
        Cmdlet      = $commands
        Verbose     = $false
        ErrorAction = "Stop"
    }

    $null = Import-Module @importModuleSplatParams
    Write-Information "Imported module [$($importModuleSplatParams.Name)]"

    # Convert base64 certificate string to certificate object
    $actionMessage = "converting base64 certificate string to certificate object"

    $certificate = Get-MSEntraCertificate -CertificateBase64String $EntraIdCertificateBase64String -CertificatePassword $EntraIdCertificatePassword

    Write-Verbose "Converted base64 certificate string to certificate object"

    # Retrieving certificate
    $actionMessage = "retrieving certificate"
    $certificate = Get-MSEntraCertificate -CertificateBase64String $EntraIdCertificateBase64String -CertificatePassword $EntraIdCertificatePassword

    # Connect to Microsoft Exchange Online
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/connect-exchangeonline?view=exchange-ps
    $actionMessage = "connecting to Microsoft Exchange Online"

    $createExchangeSessionSplatParams = @{
        Organization          = $EntraIdOrganization
        AppID                 = $EntraIdAppId
        Certificate           = $certificate
        CommandName           = $commands
        ShowBanner            = $false
        ShowProgress          = $false
        TrackPerformance      = $false
        SkipLoadingCmdletHelp = $true
        SkipLoadingFormatData = $true
        ErrorAction           = "Stop"
    }

    $null = Connect-ExchangeOnline @createExchangeSessionSplatParams
    
    Write-Information "Successfully connected to Exchange Online"

    # Get Exchange Online Groups
    $actionMessage = "querying Microsoft Exchange Online Groups that match filter [$exchangeOnlineGroupsFilter] and retrieving properties [$($exchangeOnlineGroupPropertiesToRetrieve -join ", ")]"
    $getMicrosoftExchangeOnlineGroupsSplatParams = @{
        ResultSize  = "Unlimited"
        Verbose     = $false
        ErrorAction = 'Stop'
    }

    # Only apply filter if specified, otherwise get all Groups
    if (-not[string]::IsNullOrEmpty($exchangeOnlineGroupsFilter)) {
        $getMicrosoftExchangeOnlineGroupsSplatParams['Filter'] = $exchangeOnlineGroupsFilter
    }

    $exchangeOnlineGroups = Get-DistributionGroup @getMicrosoftExchangeOnlineGroupsSplatParams | Select-Object $exchangeOnlineGroupPropertiesToRetrieve
    Write-StatusMessage -Event Success -Message "Successfully queried Exchange Online groups that match filter [$exchangeOnlineGroupsFilter]. Result count: $(($exchangeOnlineGroups | Measure-Object).Count)"

    # Build list of source objects in scope based on query results (to use in further actions)
    $sourceObjectsInScope = [System.Collections.Generic.List[Object]]::New()
    foreach ($exchangeOnlineGroup in $exchangeOnlineGroups) {
        [void]$sourceObjectsInScope.Add($exchangeOnlineGroup)
    }

    if (($sourceObjectsInScope | Measure-Object).Count -eq 0) {
        Write-SummaryMessage -Event "Failed" -Message "No Source objects in scope have been found"
        exit
    }

    # Create indexed hashtable for fast source object lookups
    # Index by product code for efficient matching during product updates
    # NOTE: This hashtable is created from ALL source objects to ensure correct obsolete product detection
    # NOTE: This assumes Code template starts with $productIdentifierPrefix. If you customize the Code template,
    #       ensure it still starts with the $productIdentifierPrefix for proper matching.
    $sourceObjectsInScopeGrouped = $sourceObjectsInScope | Group-Object -Property { ("$productIdentifierPrefix" + "$($_.$sourceObjectUniqueProperty)").Replace("-", "") } -AsHashTable -AsString
}
catch {
    $ex = $PSItem
    if ($($ex.Exception.GetType().FullName -eq 'Microsoft.PowerShell.Commands.HttpResponseException') -or
        $($ex.Exception.GetType().FullName -eq 'System.Net.WebException')) {
        $errorObj = Resolve-ExchangeOnlineError -ErrorObject $ex
        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
        $warningMessage = "Error at Line [$($errorObj.ScriptLineNumber)]: $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
    }
    else {
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
    }
    Write-StatusMessage -Event "Error" -Message $warningMessage
    Write-SummaryMessage -Event "Failed" -Message $errorMessage

    # Note: Not exiting here to ensure the Disconnect-ExchangeOnline command in the finally block is executed to clean up the session properly
    # Set critical error flag to true to indicate that a critical error occurred during Exchange Online actions. This will be used in the finally block to determine whether to exit the script to prevent further execution.
    $criticalErrorOccurred = $true
}
finally {
    # Disconnect from Microsoft Exchange Online
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/disconnect-exchangeonline?view=exchange-ps
    $actionMessage = "disconnecting from Microsoft Exchange Online"

    $deleteExchangeSessionSplatParams = @{
        Confirm     = $false
        ErrorAction = "Stop"
    }

    $null = Disconnect-ExchangeOnline @deleteExchangeSessionSplatParams
    
    Write-Information "Disconnected from Microsoft Exchange Online"

    # Note: Exit with error if critical error occurred to prevent further execution
    if ($criticalErrorOccurred -eq $true) {
        exit
    }
}

Write-StatusMessage -Event Information -Message "------[HelloID]------"
try {
    # Create authorization headers with HelloID API key
    $actionMessage = "creating authorization headers with HelloID API key"

    $pair = "$($helloIDPortalApiKey):$($helloIDPortalApiSecret)"
    $bytes = [System.Text.Encoding]::ASCII.GetBytes($pair)
    $base64 = [System.Convert]::ToBase64String($bytes)
    $key = "Basic $base64"
    $helloIDHeaders = @{"authorization" = $Key }

    Write-Verbose "Created authorization headers with HelloID API key"

    # Get HelloID agent pools
    $actionMessage = "querying agent pools from HelloID"
    $getHelloIDAgentPoolsSplatParams = @{
        Uri       = "$($helloIDPortalBaseUrl)/api/v1/agentpools"
        Method    = 'GET'
        Headers   = $helloIDHeaders
        UsePaging = $true
    }
    $helloIDAgentPools = Invoke-HelloIDRestMethod @getHelloIDAgentPoolsSplatParams

    # Create indexed hashtable for fast agent pool lookups
    # Index by name for efficient matching during product action calculations
    $helloIDAgentPoolsGrouped = $helloIDAgentPools | Group-Object -Property "name" -AsHashTable -AsString

    # Filter for default agent pool
    $actionMessage = "filtering for default agent pool"
    $defaultHelloIDAgentPool = $null
    $defaultHelloIDAgentPool = $helloIDAgentPools | Where-Object { $_.options -eq "1" }
    
    Write-StatusMessage -Event Success -Message "Successfully queried agent pools from HelloID. Result count: $(($helloIDAgentPools | Measure-Object).Count)"

    # Get HelloID products
    $actionMessage = "querying Self service products from HelloID"
    $getHelloIDProductsSplatParams = @{
        Uri       = "$($helloIDPortalBaseUrl)/api/v1/products"
        Method    = 'GET'
        Headers   = $helloIDHeaders
        UsePaging = $true
    }
    $helloIDSelfServiceProducts = Invoke-HelloIDRestMethod @getHelloIDProductsSplatParams

    # Filter for products with specified ProductSKU prefix
    $actionMessage = "filtering products with specified SKU prefix [$productIdentifierPrefix]"
    # NOTE: This assumes Code template starts with productIdentifierPrefix. If you customize the Code template,
    #       ensure it still starts with the productIdentifierPrefix for proper filtering.
    $helloIDSelfServiceProductsInScope = $null
    $helloIDSelfServiceProductsInScope = $helloIDSelfServiceProducts | Where-Object { $_.code -like "$productIdentifierPrefix*" }

    $helloIDSelfServiceProductsInScopeGrouped = $helloIDSelfServiceProductsInScope | Group-Object -Property "code" -AsHashTable -AsString
    Write-StatusMessage -Event Success -Message "Successfully queried Self service products from HelloID (after filtering for products with specified SKU prefix). Result count: $(($helloIDSelfServiceProductsInScope | Measure-Object).Count)"

    # Validate Form exists if specified
    if (-not [string]::IsNullOrEmpty($productFormId)) {
        $actionMessage = "validating form with ID [$productFormId] exists in HelloID"
        $getHelloIDFormSplatParams = @{
            Uri       = "$($helloIDPortalBaseUrl)/api/v1/forms/$($productFormId)"
            Method    = 'GET'
            Headers   = $helloIDHeaders
            UsePaging = $false
        }
        $formCheck = Invoke-HelloIDRestMethod @getHelloIDFormSplatParams
        Write-StatusMessage -Event Success -Message "Validated: Form [$($formCheck.name)] exists in HelloID (ID: $productFormId)"
    }

    # Get HelloID groups
    $actionMessage = "querying groups from HelloID"
    $getHelloIDGroupsSplatParams = @{
        Uri       = "$($helloIDPortalBaseUrl)/api/v1/groups"
        Method    = 'GET'
        Headers   = $helloIDHeaders
        UsePaging = $true
    }
    $helloIDGroups = Invoke-HelloIDRestMethod @getHelloIDGroupsSplatParams

    $helloIDGroupsInScope = $null
    $helloIDGroupsInScope = @($helloIDGroups | Where-Object { $_.isDeleted -ne $true })

    $helloIDGroupsInScope | Add-Member -MemberType NoteProperty -Name SourceAndName -Value $null
    $helloIDGroupsInScope | ForEach-Object {
        if ([string]::IsNullOrEmpty($_.source)) {
            $_.source = "Local"
        }
        $_.SourceAndName = "$($_.source)/$($_.name)"
    }
    $helloIDGroupsInScopeGroupedBySourceAndName = $helloIDGroupsInScope | Group-Object -Property "SourceAndName" -AsHashTable -AsString
    Write-StatusMessage -Event Success -Message "Successfully queried Groups from HelloID. Result count: $(($helloIDGroupsInScope | Measure-Object).Count)"

    # Get HelloID selfservice categories
    $actionMessage = "querying Self service categories from HelloID"
    $getHelloIDSelfserviceCategoriesSplatParams = @{
        Uri       = "$($helloIDPortalBaseUrl)/api/v1/selfservice/categories"
        Method    = 'GET'
        Headers   = $helloIDHeaders
        UsePaging = $true
    }
    $helloIDSelfserviceCategories = Invoke-HelloIDRestMethod @getHelloIDSelfserviceCategoriesSplatParams
    $helloIDSelfserviceCategoriesGrouped = $helloIDSelfserviceCategories | Group-Object -Property name -AsHashTable -AsString
    Write-StatusMessage -Event Success -Message "Successfully queried Self service categories from HelloID. Result count: $(($helloIDSelfserviceCategories | Measure-Object).Count)"
}
catch {
    $ex = $PSItem
    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
        $errorObj = Resolve-HelloIDError -ErrorObject $ex
        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
    }
    else {
        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }
    Write-StatusMessage -Event "Error" -Message $warningMessage
    Write-SummaryMessage -Event "Failed" -Message $errorMessage
    exit
}

Write-StatusMessage -Event Information -Message "------[Calculations of combined data]------"
# Show test run configuration if enabled
if ($testRun -eq $true) {
    Write-StatusMessage -Event Information -Message "Test run enabled with operation limits:"
    Write-StatusMessage -Event Information -Message "  Max Creates: $testRunMaxCreates"
    Write-StatusMessage -Event Information -Message "  Max Updates: $testRunMaxUpdates"
    Write-StatusMessage -Event Information -Message "  Max Deletes: $testRunMaxDeletes"
}
# Calculate new and obsolete products
try {
    # Generate sample product config to determine category and access groups needed
    $actionMessage = "generating sample product configuration to determine category and access groups"
    $sampleSourceObject = $sourceObjectsInScope[0]
    $sampleProductConfigSplatParams = @{
        SourceObject               = $sampleSourceObject
        ProductIdentifierPrefix    = $productIdentifierPrefix
        SourceObjectUniqueProperty = $sourceObjectUniqueProperty
    }
    $sampleProductConfig = New-HelloIDProductConfiguration @sampleProductConfigSplatParams

    # Validate/create category
    $actionMessage = "validating category [$($sampleProductConfig.Category)]"
    $categoryName = $sampleProductConfig.Category
    if (-not $helloIDSelfserviceCategoriesGrouped.ContainsKey($categoryName)) {
        if ($createCategoryIfNotExists -eq $true) {
            # Create the category
            try {
                $actionMessage = "creating category [$categoryName]"
                $categoryBody = @{
                    name      = $categoryName
                    isEnabled = $categoryIsEnabled
                    useFaIcon = $categoryUseFaIcon
                    faIcon    = "fa-$($categoryFaIcon)"
                    icon      = $categoryIcon
                }

                $createHelloIDSelfserviceCategorySplatParams = @{
                    Uri     = "$($helloIDPortalBaseUrl)/api/v1/selfservice/categories"
                    Method  = 'POST'
                    Headers = $helloIDHeaders
                    Body    = ($categoryBody | ConvertTo-Json -Depth 10)
                }

                if ($dryRun -eq $false) {
                    $createdCategory = Invoke-HelloIDRestMethod @createHelloIDSelfserviceCategorySplatParams
                    $helloIDSelfserviceCategoriesGrouped[$categoryName] = $createdCategory
                    Write-StatusMessage -Event Success -Message "Successfully created HelloID Self service Category [$categoryName]"
                }
                else {
                    Write-StatusMessage -Event Warning -Message "DryRun: Would create HelloID Self service Category [$categoryName]"
                    # Create a mock category object for dry run
                    $mockCategory = [PSCustomObject]@{
                        selfServiceCategoryGUID = "00000000-0000-0000-0000-000000000000"
                        name                    = $categoryName
                        isEnabled               = $categoryIsEnabled
                        useFaIcon               = $categoryUseFaIcon
                        faIcon                  = "fa-$($categoryFaIcon)"
                        icon                    = $categoryIcon
                    }
                    $helloIDSelfserviceCategoriesGrouped[$categoryName] = $mockCategory
                }
            }
            catch {
                $ex = $PSItem
                if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                    $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                    $errorObj = Resolve-HelloIDError -ErrorObject $ex
                    $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                    $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                }
                else {
                    $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                    $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                }
                Write-StatusMessage -Event "Error" -Message $warningMessage
                Write-SummaryMessage -Event "Failed" -Message $errorMessage
                exit
            }
        }
        else {
            Write-SummaryMessage -Event "Failed" -Message "No HelloID Self service Categories have been found with the name [$categoryName]. Either change this to an existing category name or set `$createCategoryIfNotExists = `$true to create it automatically."
            exit
        }
    }
    else {
        Write-StatusMessage -Event Success -Message "Category [$categoryName] already exists in HelloID"
    }

    # Validate access groups
    if (($sampleProductConfig.AccessGroups | Measure-Object).Count -gt 0) {
        $actionMessage = "validating access group(s): [$($sampleProductConfig.AccessGroups -join ', ')]"

        $validatedGroups = 0
        $missingGroups = @()
        foreach ($accessGroup in $sampleProductConfig.AccessGroups) {
            $actionMessage = "validating access group [$accessGroup]"
            $accessGroupExists = $helloIDGroupsInScopeGroupedBySourceAndName.ContainsKey($accessGroup)
            if (-not $accessGroupExists) {
                $missingGroups += $accessGroup
            }
            else {
                $validatedGroups++
            }
        }
        
        if (($missingGroups | Measure-Object).Count -gt 0) {
            Write-StatusMessage -Event Warning -Message "Access group(s) [$($missingGroups -join ', ')] do not exist in HelloID. Products will be created but these groups will NOT be added."
        }
        
        if ($validatedGroups -gt 0) {
            Write-StatusMessage -Event Success -Message "Validated: $validatedGroups access group(s) exist in HelloID"
        }
    }
    else {
        Write-StatusMessage -Event Information -Message "No access groups configured. Products will only be visible to product owner/manager."
    }

    # Build product objects for all source objects
    # In test run mode, we build all products but limit operations per type later
    $actionMessage = "building product objects for $(($sourceObjectsInScope | Measure-Object).Count) source object(s)"
    Write-StatusMessage -Event Information -Message "Building product objects for $(($sourceObjectsInScope | Measure-Object).Count) source object(s)..."
    $productObjects = [System.Collections.ArrayList]@()
    foreach ($sourceObjectInScope in $sourceObjectsInScope) {
        $actionMessage = "processing source object [$($sourceObjectInScope.DisplayName) ($($sourceObjectInScope.$sourceObjectUniqueProperty))]"
        # Get product configuration from configuration function
        $newProductConfigSplatParams = @{
            SourceObject               = $sourceObjectInScope
            ProductIdentifierPrefix    = $productIdentifierPrefix
            SourceObjectUniqueProperty = $sourceObjectUniqueProperty
        }
        $productConfig = New-HelloIDProductConfiguration @newProductConfigSplatParams
        
        # Define agent pool to use for product
        $productAgentPoolId = $null
        if (-not[String]::IsNullOrEmpty($productConfig.AgentPool)) {
            $agentPool = $helloIDAgentPoolsGrouped["$($productConfig.AgentPool)"]
            if ($null -eq $agentPool) {
                $errorMessage = "No agent pool found with name [$($productConfig.AgentPool)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                Write-StatusMessage -Event "Error" -Message $errorMessage
                Write-SummaryMessage -Event "Failed" -Message $errorMessage
                exit
            }
            $productAgentPoolId = $helloIDAgentPoolsGrouped["$($productConfig.AgentPool)"].agentPoolGUID
        }
        else {
            $productAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
        }


        # Calculate product code to check if product already exists
        $calculatedProductCode = $productConfig.Code.Replace("-", "")
        $productAlreadyExists = $calculatedProductCode -in $helloIDSelfServiceProductsInScope.code
        
        # Define ManagedBy Group
        if ( $resourceOwnerMode -eq "Calculated" ) {
            # Calculate resource owner group using helper function
            $resourceOwnerGroupName = Get-ResourceOwnerGroupName -SourceObjectDisplayName $sourceObjectInScope.DisplayName -IncludeSourcePrefix $true
        }
        else {
            # Fixed mode - use specified resource owner group
            $resourceOwnerGroupName = $productResourceOwner
        }

        # Get HelloID Resource Owner Group and create if it doesn't exist
        $helloIDResourceOwnerGroup = $null
        if (-not[string]::IsNullOrEmpty($resourceOwnerGroupName)) {
            $helloIDResourceOwnerGroup = $helloIDGroupsInScopeGroupedBySourceAndName["$($resourceOwnerGroupName)"]
            
            # Validate that only one group is found (not multiple with the same name)
            if (($helloIDResourceOwnerGroup | Measure-Object).Count -gt 1) {
                $errorMessage = "Found [$(($helloIDResourceOwnerGroup | Measure-Object).Count)] groups with the name [$resourceOwnerGroupName]. Only one unique group (Source + Name combination) is allowed per resource owner group name. Please clean up the duplicate groups in HelloID so that the Source/Name combination is unique."
                Write-StatusMessage -Event "Error" -Message $errorMessage
                Write-SummaryMessage -Event "Failed" -Message $errorMessage
                exit
            }
            
            if ($null -eq $helloIDResourceOwnerGroup) {
                # Only create group if:
                # 1. It's a Local group (otherwise sync should handle this)
                # 2. Product doesn't already exist (if it exists, updateResourceOwnerGroupOnNameChange will handle group rename)
                if ($resourceOwnerGroupName -like "Local/*" -and -not $productAlreadyExists) {
                    # Create HelloID Resource Owner Group
                    try {
                        $actionMessage = "creating new resource owner group [$resourceOwnerGroupName] for product [$($productConfig.Name)]"
                        $helloIDGroupBody = @{
                            Name      = "$($resourceOwnerGroupName.replace('Local/', ''))"
                            IsEnabled = $true
                            Source    = "Local"
                        }

                        $createHelloIDGroupSplatParams = @{
                            Uri     = "$($helloIDPortalBaseUrl)/api/v1/groups"
                            Method  = 'POST'
                            Headers = $helloIDHeaders
                            Body    = ($helloIDGroupBody | ConvertTo-Json -Depth 10)
                        }

                        if ($dryRun -eq $false) {
                            $helloIDResourceOwnerGroup = Invoke-HelloIDRestMethod @createHelloIDGroupSplatParams
                            
                            # Add newly created group to the hashtable so it can be reused for subsequent products
                            $helloIDGroupsInScopeGroupedBySourceAndName[$resourceOwnerGroupName] = $helloIDResourceOwnerGroup
        
                            if ($verboseLogging -eq $true) {
                                Write-Verbose "Successfully created new resource owner group [$($resourceOwnerGroupName)] for HelloID Self service Product [$($productConfig.Name)]"
                            }
                        }
                        else {
                            if ($verboseLogging -eq $true) {
                                Write-Verbose "DryRun: Would create new resource owner group [$($resourceOwnerGroupName)] for HelloID Self service Product [$($productConfig.Name)]"
                                Write-StatusMessage -Event Information -Message "DryRun: Would create new resource owner group [$($resourceOwnerGroupName)] for HelloID Self service Product [$($productConfig.Name)]"
                            }
                        }
                    }
                    catch {
                        $ex = $PSItem
                        if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                            $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                            $errorObj = Resolve-HelloIDError -ErrorObject $ex
                            $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                            $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                        }
                        else {
                            $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                            $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                        }
                        Write-StatusMessage -Event "Error" -Message $warningMessage
                        Write-SummaryMessage -Event "Failed" -Message $errorMessage
                        exit
                    }
                }
                elseif ($productAlreadyExists) {
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "Skipping resource owner group creation for existing product [$($productConfig.Name)]. Group [$($resourceOwnerGroupName)] not found, but will be handled by updateResourceOwnerGroupOnNameChange if needed."
                    }
                }
                else {
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "No resource owner group [$($resourceOwnerGroupName)] found for HelloID Self service Product [$($productConfig.Name)]"
                    }
                }
            }
        }

        # Define actions for product
        $actionMessage = "defining actions for HelloID Self service Product [$($productConfig.Name)]"
        #region Define On Request actions
        $onRequestActions = [System.Collections.Generic.list[object]]@()
        $productConfig.onRequest | ForEach-Object {
            $actionAgentPoolId = $null
            if (-not[String]::IsNullOrEmpty($_.agentPoolName)) {
                $agentPool = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"]
                if ($null -eq $agentPool) {
                    $errorMessage = "No agent pool found with name [$($_.agentPoolName)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                    Write-StatusMessage -Event "Error" -Message $errorMessage
                    Write-SummaryMessage -Event "Failed" -Message $errorMessage
                    exit
                }
                $actionAgentPoolId = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"].agentPoolGUID
            }
            else {
                $actionAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
            }

            [void]$onRequestActions.Add([PSCustomObject]@{
                    id          = "" # supplying an id when creating a product action is not supported. You have to leave the 'id' property empty or leave the property out alltogether when creating a new product action
                    name        = $_.name
                    script      = Get-Variable -Name $_.scriptVariableName -ValueOnly
                    agentPoolId = $actionAgentPoolId
                    runInCloud  = $_.runInCloud
                })
        }
        #endregion Define On Request actions

        #region Define On Approve actions
        $onApproveActions = [System.Collections.Generic.list[object]]@()
        $productConfig.onApprove | ForEach-Object {
            $actionAgentPoolId = $null
            if (-not[String]::IsNullOrEmpty($_.agentPoolName)) {
                $agentPool = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"]
                if ($null -eq $agentPool) {
                    $errorMessage = "No agent pool found with name [$($_.agentPoolName)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                    Write-StatusMessage -Event "Error" -Message $errorMessage
                    Write-SummaryMessage -Event "Failed" -Message $errorMessage
                    exit
                }
                $actionAgentPoolId = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"].agentPoolGUID
            }
            else {
                $actionAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
            }

            [void]$onApproveActions.Add([PSCustomObject]@{
                    id          = "" # supplying an id when creating a product action is not supported. You have to leave the 'id' property empty or leave the property out alltogether when creating a new product action
                    name        = $_.name
                    script      = Get-Variable -Name $_.scriptVariableName -ValueOnly
                    agentPoolId = $actionAgentPoolId
                    runInCloud  = $_.runInCloud
                })
        }
        #endregion Define On Approve actions

        #region Define On Deny actions
        $onDenyActions = [System.Collections.Generic.list[object]]@()
        $productConfig.onDeny | ForEach-Object {
            $actionAgentPoolId = $null
            if (-not[String]::IsNullOrEmpty($_.agentPoolName)) {
                $agentPool = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"]
                if ($null -eq $agentPool) {
                    $errorMessage = "No agent pool found with name [$($_.agentPoolName)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                    Write-StatusMessage -Event "Error" -Message $errorMessage
                    Write-SummaryMessage -Event "Failed" -Message $errorMessage
                    exit
                }
                $actionAgentPoolId = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"].agentPoolGUID
            }
            else {
                $actionAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
            }

            [void]$onDenyActions.Add([PSCustomObject]@{
                    id          = "" # supplying an id when creating a product action is not supported. You have to leave the 'id' property empty or leave the property out alltogether when creating a new product action
                    name        = $_.name
                    script      = Get-Variable -Name $_.scriptVariableName -ValueOnly
                    agentPoolId = $actionAgentPoolId
                    runInCloud  = $_.runInCloud
                })
        }
        #endregion Define On Deny actions

        #region Define On Return actions
        $onReturnActions = [System.Collections.Generic.list[object]]@()
        $productConfig.onReturn | ForEach-Object {
            $actionAgentPoolId = $null
            if (-not[String]::IsNullOrEmpty($_.agentPoolName)) {
                $agentPool = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"]
                if ($null -eq $agentPool) {
                    $errorMessage = "No agent pool found with name [$($_.agentPoolName)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                    Write-StatusMessage -Event "Error" -Message $errorMessage
                    Write-SummaryMessage -Event "Failed" -Message $errorMessage
                    exit
                }
                $actionAgentPoolId = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"].agentPoolGUID
            }
            else {
                $actionAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
            }

            [void]$onReturnActions.Add([PSCustomObject]@{
                    id          = "" # supplying an id when creating a product action is not supported. You have to leave the 'id' property empty or leave the property out alltogether when creating a new product action
                    name        = $_.name
                    script      = Get-Variable -Name $_.scriptVariableName -ValueOnly
                    agentPoolId = $actionAgentPoolId
                    runInCloud  = $_.runInCloud
                })
        }
        #endregion Define On Return actions

        #region Define On Withdrawn actions
        $onWithdrawnActions = [System.Collections.Generic.list[object]]@()
        $productConfig.onWithdrawn | ForEach-Object {
            $actionAgentPoolId = $null
            if (-not[String]::IsNullOrEmpty($_.agentPoolName)) {
                $agentPool = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"]
                if ($null -eq $agentPool) {
                    $errorMessage = "No agent pool found with name [$($_.agentPoolName)]. Please check your configuration and ensure the specified agent pool exists in HelloID."
                    Write-StatusMessage -Event "Error" -Message $errorMessage
                    Write-SummaryMessage -Event "Failed" -Message $errorMessage
                    exit
                }
                $actionAgentPoolId = $helloIDAgentPoolsGrouped["$($_.agentPoolName)"].agentPoolGUID
            }
            else {
                $actionAgentPoolId = "$($defaultHelloIDAgentPool.agentPoolGUID)" # Use default agent pool if not specified
            }

            [void]$onWithdrawnActions.Add([PSCustomObject]@{
                    id          = "" # supplying an id when creating a product action is not supported. You have to leave the 'id' property empty or leave the property out alltogether when creating a new product action
                    name        = $_.name
                    script      = Get-Variable -Name $_.scriptVariableName -ValueOnly
                    agentPoolId = $actionAgentPoolId
                    runInCloud  = $_.runInCloud
                })
        }
        #endregion Define On Withdrawn actions

        #region Define Access Groups
        $actionMessage = "defining access groups for HelloID Self service Product [$($productConfig.Name)]"
        $accessGroupsArray = [System.Collections.ArrayList]@()
        if (($productConfig.AccessGroups | Measure-Object).Count -gt 0) {
            foreach ($accessGroup in $productConfig.AccessGroups) {
                $helloIDAccessGroup = $helloIDGroupsInScopeGroupedBySourceAndName["$accessGroup"]
                if (-not $null -eq $helloIDAccessGroup) {
                    $groupObject = @{
                        id   = $helloIDAccessGroup.groupGuid
                        name = $helloIDAccessGroup.name
                    }
                    [void]$accessGroupsArray.Add($groupObject)
                    
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "Adding access group [$($helloIDAccessGroup.Name)] to product [$($sourceObjectInScope.DisplayName)]"
                    }
                }
                else {
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "Access group [$accessGroup] does not exist in HelloID - skipping for product [$($sourceObjectInScope.DisplayName)]"
                    }
                }
            }
        }
        #endregion Define Access Groups

        # Build product object directly
        $actionMessage = "building product object for HelloID Self service Product [$($productConfig.Name)]"
        $productObject = [PSCustomObject]@{
            # General Properties
            sourceIdentifier           = $productConfig.SourceIdentifier
            name                       = $productConfig.Name
            description                = $productConfig.Description
            # Remove dashes and convert to uppercase for HelloID compatibility
            code                       = $productConfig.Code.Replace("-", "")#.ToUpper()
            
            # Resource Owner
            resourceOwnerGroup         = [PSCustomObject]@{
                id = $helloIDResourceOwnerGroup.groupGuid
            }
            
            # Approval & Workflow
            approvalWorkflow           = if ($productConfig.ApprovalWorkflowId) { 
                [PSCustomObject]@{
                    id = $productConfig.ApprovalWorkflowId
                }
            }
            else { 
                $null 
            }
            
            # Pricing
            showPrice                  = $productConfig.ShowPrice
            price                      = $productConfig.Price
            
            # Visibility & Access
            visibility                 = $productConfig.Visibility
            requestComment             = $productConfig.RequestCommentOption
            allowMultipleRequests      = $productConfig.AllowMultipleRequests
            
            # Limits & Risk
            maxCount                   = $productConfig.MaxCount
            hasRiskFactor              = $productConfig.HasRiskFactor
            riskFactor                 = $productConfig.RiskFactor
            
            # Appearance
            icon                       = $productConfig.Icon
            useFaIcon                  = $productConfig.UseFaIcon
            faIcon                     = if ($productConfig.UseFaIcon -and -not [string]::IsNullOrEmpty($productConfig.FaIcon)) { 
                "fa-$($productConfig.FaIcon)" 
            }
            else { 
                $null 
            }
            
            # Category
            categories                 = @(
                [PSCustomObject]@{
                    id = "$($helloIDSelfserviceCategoriesGrouped[$productConfig.Category].selfServiceCategoryGUID)"
                }
            )
            
            # Agent Pool
            agentPool                  = [PSCustomObject]@{
                id = "$($productAgentPoolId)"
            }
            
            # Lifecycle
            returnOnUserDisable        = $productConfig.ReturnOnUserDisable
            
            # Form
            dynamicForm                = if ($productConfig.FormId) { 
                [PSCustomObject]@{ id = $productConfig.FormId } 
            }
            else { 
                $null 
            }

            # Actions
            onRequest                  = $onRequestActions
            onApprove                  = $onApproveActions
            onDeny                     = $onDenyActions
            onReturn                   = $onReturnActions
            onWithdrawn                = $onWithdrawnActions

            # Access Groups
            accessGroups               = $accessGroupsArray
            
            # Time Limit
            hasTimeLimit               = $productConfig.HasTimeLimit
            managerCanOverrideDuration = $productConfig.ManagerCanOverrideDuration
            limitType                  = $productConfig.LimitType
            ownershipMaxDuration       = $productConfig.OwnershipMaxDuration
        }

        [void]$productObjects.Add($productObject)
    }

    # Build action name to script variable mapping from product definitions
    # This allows automatic detection of which script variable corresponds to which action name
    $actionMessage = "building action name to script variable mapping from product definitions"
    $actionScriptMapping = @{}
    if (($productObjects | Measure-Object).Count -gt 0) {
        $sampleProduct = $productObjects[0]
        
        foreach ($actionType in @("onRequest", "onApprove", "onDeny", "onReturn", "onWithdrawn")) {
            if ($null -ne $sampleProduct.$actionType) {
                foreach ($action in $sampleProduct.$actionType) {
                    # Store the mapping: ActionName -> ScriptContent
                    # We'll match this later to find which variable contains this script
                    if (-not [string]::IsNullOrEmpty($action.name) -and -not [string]::IsNullOrEmpty($action.script)) {
                        $actionScriptMapping[$action.name] = $action.script
                    }
                }
            }
        }
        
        if ($verboseLogging -eq $true) {
            Write-Verbose "Built action-to-script mapping for $(($actionScriptMapping | Measure-Object).Count) action(s)"
        }
    }

    # Define product to create
    $actionMessage = "defining products to create based on comparison of source data and existing HelloID products in scope"
    $newProducts = [System.Collections.ArrayList]@()
    $newProducts = $productObjects | Where-Object { $_.Code -notin $helloIDSelfServiceProductsInScope.code }

    # Define products to revoke
    $actionMessage = "defining products to revoke based on comparison of source data and existing HelloID products in scope"
    $obsoleteProducts = [System.Collections.ArrayList]@()
    $obsoleteProducts = $helloIDSelfServiceProductsInScope | Where-Object { $_.code -notin $productObjects.Code }

    # Define products already existing
    $actionMessage = "defining products already existing based on comparison of source data and existing HelloID products in scope"
    $existingProducts = [System.Collections.ArrayList]@()
    $existingProducts = $productObjects | Where-Object { $_.code -in $helloIDSelfServiceProductsInScope.Code }

    # Define total products (existing + new products)
    $totalProducts = ($(($existingProducts | Measure-Object).Count) + $(($newProducts | Measure-Object).Count))

    # Apply test run limits per operation type
    if ($testRun -eq $true) {
        $actionMessage = "applying test run limits to operations"
        $originalCreateCount = ($newProducts | Measure-Object).Count
        $originalUpdateCount = ($existingProducts | Measure-Object).Count
        $originalDeleteCount = ($obsoleteProducts | Measure-Object).Count
        
        $limitApplied = $false
        
        # Limit creates
        if ($testRunMaxCreates -ge 0 -and $originalCreateCount -gt $testRunMaxCreates) {
            Write-StatusMessage -Event Warning -Message "Test run: Limiting creates from $originalCreateCount to $testRunMaxCreates"
            $newProducts = [System.Collections.ArrayList]@($newProducts | Select-Object -First $testRunMaxCreates)
            $limitApplied = $true
        }
        
        # Limit updates (only if update flags are enabled)
        if ($overwriteExistingProduct -eq $true -or $overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true -or $accessGroupUpdateBehavior -ne "None") {
            if ($testRunMaxUpdates -ge 0 -and $originalUpdateCount -gt $testRunMaxUpdates) {
                Write-StatusMessage -Event Warning -Message "Test run: Limiting updates from $originalUpdateCount to $testRunMaxUpdates"
                $existingProducts = [System.Collections.ArrayList]@($existingProducts | Select-Object -First $testRunMaxUpdates)
                $limitApplied = $true
            }
        }
        
        # Limit deletes
        if ($testRunMaxDeletes -ge 0 -and $originalDeleteCount -gt $testRunMaxDeletes) {
            Write-StatusMessage -Event Warning -Message "Test run: Limiting deletes from $originalDeleteCount to $testRunMaxDeletes"
            $obsoleteProducts = [System.Collections.ArrayList]@($obsoleteProducts | Select-Object -First $testRunMaxDeletes)
            $limitApplied = $true
        }
        
        if ($limitApplied) {
            $finalCreateCount = ($newProducts | Measure-Object).Count
            $finalUpdateCount = ($existingProducts | Measure-Object).Count
            $finalDeleteCount = ($obsoleteProducts | Measure-Object).Count
            Write-StatusMessage -Event Success -Message "Test run: Will perform $finalCreateCount create(s), $finalUpdateCount update(s), $finalDeleteCount delete(s)"
        }
        else {
            Write-StatusMessage -Event Information -Message "Test run: All operations are within limits ($originalCreateCount creates, $originalUpdateCount updates, $originalDeleteCount deletes)"
        }
    }
    
    # Determine which existing products actually need updates (only when update settings are enabled)
    $actionMessage = "analyzing which existing products need updates"
    $productsNeedingUpdate = [System.Collections.ArrayList]@()
    
    # Statistics for detailed logging (track reasons for updates)
    $updateStatistics = @{
        PropertyUpdates           = 0
        OverwriteActions          = 0  # Count products that will have actions overwritten
        AddMissingActions         = 0  # Count products that will have missing actions added
        RemoveUnconfiguredActions = 0  # Count products that will have unconfigured actions removed
        AccessGroupUpdates        = 0
        ResourceOwnerGroupRenames = 0  # Track how many products will have resource owner group renamed
        ResourceOwnerGroupDeletes = 0  # Track how many resource owner groups will be deleted with products
        ChangedProperties         = @{}  # Dictionary to count which properties change
    }
    
    # Store detailed info for verbose logging (shown after summary)
    $productsWithPropertyChanges = @()
    $productsWithActionUpdates = @()
    $productsWithAccessGroupUpdates = @()
    $productsWithResourceOwnerGroupRenames = @()
    $productsWithResourceOwnerGroupDeletes = @()
    
    # Cache for full product details (to avoid duplicate API calls in processing section)
    $fullProductDetailsCache = @{}
    
    # Store complete update information per product (ready for processing section to execute)
    $productUpdateInstructions = @{}
    
    if ($overwriteExistingProduct -eq $true -or $overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true -or $accessGroupUpdateBehavior -ne "None") {
        foreach ($existingProduct in $existingProducts) {
            try {
                # Get basic product info from grouped list (has name, description, etc - most properties)
                $basicProductInfo = $helloIDSelfServiceProductsInScopeGrouped[$existingProduct.Code]
                
                # If it's a collection, take the first item
                if ($basicProductInfo -is [System.Collections.IEnumerable] -and $basicProductInfo -isnot [string]) {
                    $basicProductInfo = $basicProductInfo | Select-Object -First 1
                }
                
                if ($null -eq $basicProductInfo) {
                    # Product doesn't exist in HelloID - skip (shouldn't happen, but safety check)
                    continue
                }
                
                # Track update reasons for this product
                $needsUpdate = $false
                $updateReasons = @()
                
                # Check 1: Property updates enabled and properties differ (use basic product info - has all properties except actions)
                if ($overwriteExistingProduct -eq $true) {
                    if (($productPropertiesToUpdate | Measure-Object).Count -gt 0) {                        
                        # Compare configured properties between desired state and current state (using basic product info)
                        $splatCompareProperties = @{
                            ReferenceObject  = @($basicProductInfo.PSObject.Properties | Where-Object { $_.Name -in $productPropertiesToUpdate })
                            DifferenceObject = @($existingProduct.PSObject.Properties | Where-Object { $_.Name -in $productPropertiesToUpdate })
                        }
                        $changedProperties = (Compare-Object @splatCompareProperties -PassThru)
                        $newProperties = $changedProperties.Where( { $_.SideIndicator -eq "=>" })
                        
                        if (($newProperties | Measure-Object).Count -gt 0) {
                            $needsUpdate = $true
                            $updateReasons += "Properties"
                            $updateStatistics.PropertyUpdates++
                            
                            # Store details for verbose logging later (including old and new values)
                            $changedPropsWithValues = @()
                            foreach ($prop in $newProperties) {
                                # Get old value (current in HelloID) and new value (desired state)
                                $oldValue = $basicProductInfo.PSObject.Properties[$prop.Name].Value
                                $newValue = $existingProduct.PSObject.Properties[$prop.Name].Value

                                $changedPropsWithValues += [PSCustomObject]@{
                                    PropertyName = $prop.Name
                                    OldValue     = $oldValue
                                    NewValue     = $newValue
                                }
                            }
                            
                            $productsWithPropertyChanges += [PSCustomObject]@{
                                Product           = $existingProduct
                                ChangedProperties = $changedPropsWithValues
                            }
                            
                            # Track which properties are changing (for statistics)
                            foreach ($prop in $newProperties) {
                                if ($updateStatistics.ChangedProperties.ContainsKey($prop.Name)) {
                                    $updateStatistics.ChangedProperties[$prop.Name]++
                                }
                                else {
                                    $updateStatistics.ChangedProperties[$prop.Name] = 1
                                }
                            }
                        }
                    }
                    else {
                        # All properties will be overwritten - assume update needed
                        $needsUpdate = $true
                        $updateReasons += "Properties"
                        $updateStatistics.PropertyUpdates++
                        
                        # Store for verbose logging later
                        $productsWithPropertyChanges += [PSCustomObject]@{
                            Product           = $existingProduct
                            ChangedProperties = @()  # Empty means all properties
                        }
                    }
                }
                
                # Check 2: Action updates enabled - fetch full product details to compare actions
                if ($overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true) {
                    if (-not ($updateReasons -contains "Actions")) {
                        
                        # Fetch full product details to compare actions (actions not in basic product list)
                        try {
                            $actionMessage = "fetching full product details for [$($existingProduct.Name)] to compare actions"
                            $getProductSplatParams = @{
                                Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($basicProductInfo.productId)"
                                Method  = 'GET'
                                Headers = $helloIDHeaders
                            }
                            $fullProductInfo = Invoke-HelloIDRestMethod @getProductSplatParams
                            
                            # Cache full product details for later use in processing section
                            $fullProductDetailsCache[$existingProduct.Code] = $fullProductInfo
                            
                            # Determine what actions need to be added/removed/overwritten
                            # Using same logic as processing section (around line 4150)
                            $actionsToAdd = @()
                            $actionsToRemove = @()
                            $actionsToOverwrite = @()
                            $hasActionChanges = $false
                            
                            # Process each action type that is configured for updates
                            foreach ($actionType in $actionsToUpdate.Keys) {
                                # Get current actions for this action type from HelloID
                                $currentActionsForType = $fullProductInfo.$actionType
                                
                                # Get configured action names for this action type
                                $configuredActionNames = $actionsToUpdate[$actionType]
                                
                                # Process each configured action name
                                foreach ($actionName in $configuredActionNames) {
                                    # Get the script content from the mapping
                                    $newScriptContent = $actionScriptMapping[$actionName]
                                    
                                    if ([string]::IsNullOrEmpty($newScriptContent)) {
                                        continue
                                    }
                                    
                                    # Find matching action by name in current product
                                    $matchingCurrentAction = $currentActionsForType | Where-Object { $_.name -eq $actionName } | Select-Object -First 1
                                    
                                    if ($null -ne $matchingCurrentAction) {
                                        # Action exists - compare scripts (only if overwrite enabled)
                                        if ($overwriteExistingProductAction -eq $true) {
                                            if ($newScriptContent -ne $matchingCurrentAction.script) {
                                                # Script differs - mark for overwrite
                                                $actionsToOverwrite += [PSCustomObject]@{
                                                    Type = $actionType
                                                    Name = $actionName
                                                }
                                                $hasActionChanges = $true
                                            }
                                        }
                                    }
                                    else {
                                        # Action doesn't exist - mark for add (if enabled)
                                        if ($addMissingProductAction -eq $true) {
                                            $actionsToAdd += [PSCustomObject]@{
                                                Type = $actionType
                                                Name = $actionName
                                            }
                                            $hasActionChanges = $true
                                        }
                                    }
                                }
                                
                                # Check for actions to remove (current actions not in configuration)
                                if ($removeUnconfiguredActions -eq $true) {
                                    foreach ($currentAction in $currentActionsForType) {
                                        $isConfigured = $configuredActionNames | Where-Object { $_ -eq $currentAction.name }
                                        if ($null -eq $isConfigured) {
                                            # Action not in configuration - mark for removal
                                            $actionsToRemove += [PSCustomObject]@{
                                                Type = $actionType
                                                Name = $currentAction.name
                                            }
                                            $hasActionChanges = $true
                                        }
                                    }
                                }
                            }
                        
                            # Only add to update list if there are actual action changes
                            if ($hasActionChanges) {
                                $updateReasons += "Actions"
                            
                                # Store for verbose logging later
                                $productsWithActionUpdates += [PSCustomObject]@{
                                    Product                  = $existingProduct
                                    OverwriteExistingAction  = $overwriteExistingProductAction
                                    AddMissingAction         = $addMissingProductAction
                                    RemoveUnconfiguredAction = $removeUnconfiguredActions
                                    ActionsToAdd             = $actionsToAdd
                                    ActionsToRemove          = $actionsToRemove
                                    ActionsToOverwrite       = $actionsToOverwrite
                                }
                            
                                # Count per action type (based on actual changes detected)
                                if (($actionsToOverwrite | Measure-Object).Count -gt 0) {
                                    $updateStatistics.OverwriteActions++
                                }
                                if (($actionsToAdd | Measure-Object).Count -gt 0) {
                                    $updateStatistics.AddMissingActions++
                                }
                                if (($actionsToRemove | Measure-Object).Count -gt 0) {
                                    $updateStatistics.RemoveUnconfiguredActions++
                                }
                            
                                $needsUpdate = $true
                            }
                        }
                        catch {
                            # If we can't fetch product details for action comparison, skip this product
                            if ($verboseLogging -eq $true) {
                                Write-Verbose "Could not fetch full product details for action comparison for [$($existingProduct.Name)]: $($_.Exception.Message)"
                            }
                            # Don't count as update needed - we can't determine if actions differ
                        }
                    }
                }
                
                # Check 3: Access group updates enabled - calculate which groups to add/remove
                if ($accessGroupUpdateBehavior -ne "None") {
                    # Initialize access group changes tracking
                    $accessGroupChanges = @{
                        ToAdd    = @()
                        ToRemove = @()
                    }
                    
                    # Get full product info (fetch if not already cached from action comparison)
                    $fullProductInfo = $null
                    if ($fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                        $fullProductInfo = $fullProductDetailsCache[$existingProduct.Code]
                    }
                    else {
                        # Need to fetch full product details to get current access groups
                        try {
                            $getProductSplatParams = @{
                                Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($basicProductInfo.productId)"
                                Method  = 'GET'
                                Headers = $helloIDHeaders
                            }
                            $fullProductInfo = Invoke-HelloIDRestMethod @getProductSplatParams
                            
                            # Cache for later use in processing section
                            $fullProductDetailsCache[$existingProduct.Code] = $fullProductInfo
                        }
                        catch {
                            # If we can't fetch product details, skip access group comparison
                            if ($verboseLogging -eq $true) {
                                Write-Verbose "Could not fetch full product details for access group comparison for [$($existingProduct.Name)]: $($_.Exception.Message)"
                            }
                        }
                    }
                    
                    # Calculate access group changes if we have full product info
                    if ($null -ne $fullProductInfo) {
                        # For Replace mode: determine which groups to add/remove
                        if ($accessGroupUpdateBehavior -eq "Replace") {
                            # Get current group IDs from HelloID
                            if ($null -ne $fullProductInfo.accessGroups) {
                                $currentGroupIds = @($fullProductInfo.accessGroups | ForEach-Object { $_.id })
                            }
                            else {
                                $currentGroupIds = @()
                            }
                            
                            # Get desired group IDs from configuration
                            if ($null -ne $existingProduct.accessGroups) {
                                $desiredGroupIds = @($existingProduct.accessGroups | ForEach-Object { $_.id })
                            }
                            else {
                                $desiredGroupIds = @()
                            }
                            
                            # Groups to remove (in current but not in desired)
                            if ($null -ne $fullProductInfo.accessGroups) {
                                $accessGroupChanges.ToRemove = @($fullProductInfo.accessGroups | 
                                    Where-Object { $_.id -notin $desiredGroupIds })
                            }
                            
                            # Groups to add (in desired but not in current)
                            if ($null -ne $existingProduct.accessGroups) {
                                $accessGroupChanges.ToAdd = @($existingProduct.accessGroups | 
                                    Where-Object { $_.id -notin $currentGroupIds })
                            }
                        }
                        # For Add mode: add groups that don't exist yet
                        elseif ($accessGroupUpdateBehavior -eq "Add") {
                            # Get current group IDs from HelloID
                            if ($null -ne $fullProductInfo.accessGroups) {
                                $currentGroupIds = @($fullProductInfo.accessGroups | ForEach-Object { $_.id })
                            }
                            else {
                                $currentGroupIds = @()
                            }
                            
                            # Groups to add (in desired but not in current)
                            if ($null -ne $existingProduct.accessGroups) {
                                $accessGroupChanges.ToAdd = @($existingProduct.accessGroups | 
                                    Where-Object { $_.id -notin $currentGroupIds })
                            }
                        }
                        
                        # Only mark as needing update if there are actual changes
                        if (($accessGroupChanges.ToAdd | Measure-Object).Count -gt 0 -or 
                            ($accessGroupChanges.ToRemove | Measure-Object).Count -gt 0) {
                            
                            $updateReasons += "AccessGroups"
                            $updateStatistics.AccessGroupUpdates++
                            
                            # Store detailed info for verbose logging and processing
                            $productsWithAccessGroupUpdates += [PSCustomObject]@{
                                Product = $existingProduct
                                Changes = $accessGroupChanges
                            }
                            
                            $needsUpdate = $true
                        }
                    }
                }
                
                # Build complete update body if any update is needed (ready for processing section)
                if ($needsUpdate) {
                    $updateBody = $null
                    
                    # Start with source product (use cached full product if available, otherwise basic info)
                    if ($fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                        $sourceProduct = $fullProductDetailsCache[$existingProduct.Code]
                    }
                    else {
                        $sourceProduct = $basicProductInfo
                    }
                    
                    # Clone the source product to avoid modifying the original
                    $updateBody = $sourceProduct | ConvertTo-Json -Depth 10 | ConvertFrom-Json
                    
                    # Apply property changes if configured
                    if ($updateReasons -contains "Properties") {
                        $propInfo = $productsWithPropertyChanges | Where-Object { $_.Product.Code -eq $existingProduct.Code }
                        if ($null -ne $propInfo) {
                            foreach ($change in $propInfo.ChangedProperties) {
                                $updateBody | Add-Member -MemberType NoteProperty -Name $change.PropertyName -Value $change.NewValue -Force
                            }
                        }
                    }
                    
                    # Apply action changes if configured (complex logic - build complete action arrays)
                    if ($updateReasons -contains "Actions") {
                        # Get full product info for current actions
                        $currentProductInHelloID = $fullProductDetailsCache[$existingProduct.Code]
                        
                        if ($null -ne $currentProductInHelloID) {
                            # Process each action type that is configured for updates
                            foreach ($actionType in $actionsToUpdate.Keys) {
                                $processedActions = [System.Collections.Generic.list[object]]@()
                                
                                # Get current actions for this action type from HelloID
                                $currentActions = $currentProductInHelloID.$actionType
                                
                                # Get configured action names for this action type
                                $configuredActionNames = $actionsToUpdate[$actionType]
                                
                                # Process each configured action name
                                foreach ($actionName in $configuredActionNames) {
                                    # Get the script content from the mapping
                                    $newScriptContent = $actionScriptMapping[$actionName]
                                    
                                    if ([string]::IsNullOrEmpty($newScriptContent)) {
                                        continue
                                    }
                                    
                                    # Find matching action by name in current product
                                    $matchingCurrentAction = $currentActions | Where-Object { $_.name -eq $actionName } | Select-Object -First 1
                                    
                                    if ($null -ne $matchingCurrentAction) {
                                        # Action exists
                                        if ($overwriteExistingProductAction -eq $true) {
                                            # Overwrite with new script (keep ID)
                                            $updatedAction = [PSCustomObject]@{
                                                id          = $matchingCurrentAction.id
                                                name        = $actionName
                                                script      = $newScriptContent
                                                agentPoolId = $matchingCurrentAction.agentPoolId
                                                runInCloud  = $matchingCurrentAction.runInCloud
                                            }
                                            [void]$processedActions.Add($updatedAction)
                                        }
                                        else {
                                            # Keep as-is
                                            $preservedAction = [PSCustomObject]@{
                                                id          = $matchingCurrentAction.id
                                                name        = $matchingCurrentAction.name
                                                script      = $matchingCurrentAction.script
                                                agentPoolId = $matchingCurrentAction.agentPoolId
                                                runInCloud  = $matchingCurrentAction.runInCloud
                                            }
                                            [void]$processedActions.Add($preservedAction)
                                        }
                                    }
                                    else {
                                        # Action doesn't exist - add if enabled
                                        if ($addMissingProductAction -eq $true) {
                                            # Get agent pool and runInCloud from configured product
                                            $configuredAction = $existingProduct.$actionType | Where-Object { $_.name -eq $actionName } | Select-Object -First 1
                                            
                                            if ($null -ne $configuredAction) {
                                                $newAction = [PSCustomObject]@{
                                                    id          = ""
                                                    name        = $actionName
                                                    script      = $newScriptContent
                                                    agentPoolId = $configuredAction.agentPoolId
                                                    runInCloud  = $configuredAction.runInCloud
                                                }
                                                [void]$processedActions.Add($newAction)
                                            }
                                        }
                                    }
                                }
                                
                                # Handle unconfigured actions (actions in HelloID but not in configuration)
                                if ($removeUnconfiguredActions -eq $false) {
                                    # Preserve unconfigured actions
                                    foreach ($currentAction in $currentActions) {
                                        $isConfigured = $configuredActionNames | Where-Object { $_ -eq $currentAction.name }
                                        if ($null -eq $isConfigured) {
                                            # Action not in configuration - keep as-is
                                            $preservedAction = [PSCustomObject]@{
                                                id          = $currentAction.id
                                                name        = $currentAction.name
                                                script      = $currentAction.script
                                                agentPoolId = $currentAction.agentPoolId
                                                runInCloud  = $currentAction.runInCloud
                                            }
                                            [void]$processedActions.Add($preservedAction)
                                        }
                                    }
                                }
                                # else: removeUnconfiguredActions is true - don't add them (they get removed)
                                
                                # Add the processed actions to the update body
                                $updateBody | Add-Member -MemberType NoteProperty -Name $actionType -Value $processedActions -Force
                            }
                            
                            # Preserve action types that are NOT in the configuration
                            $actionProperties = @('onRequest', 'onApprove', 'onDeny', 'onReturn', 'onWithdrawn')
                            foreach ($actionProperty in $actionProperties) {
                                if ($actionProperty -notin $actionsToUpdate.Keys) {
                                    # Keep existing actions for this type as-is
                                    if (($currentProductInHelloID.$actionProperty | Measure-Object).Count -gt 0) {
                                        $updateBody | Add-Member -MemberType NoteProperty -Name $actionProperty -Value $currentProductInHelloID.$actionProperty -Force
                                    }
                                }
                            }
                        }
                    }
                    else {
                        # No action updates configured - preserve ALL existing actions to prevent deletion
                        # This ensures that when updating only properties, actions are not accidentally removed
                        
                        # First, ensure we have the full product details (with actions)
                        if (-not $fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                            # Full product details not in cache - fetch them now to preserve actions
                            try {
                                $actionMessage = "fetching full product details for [$($existingProduct.Name)] to preserve actions during property update"
                                $getProductSplatParams = @{
                                    Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($basicProductInfo.productId)"
                                    Method  = 'GET'
                                    Headers = $helloIDHeaders
                                }
                                $fullProductInfo = Invoke-HelloIDRestMethod @getProductSplatParams
                                
                                # Cache for later use
                                $fullProductDetailsCache[$existingProduct.Code] = $fullProductInfo
                            }
                            catch {
                                # If fetching fails, log warning but continue (actions may be lost)
                                Write-StatusMessage -Event Warning -Message "Failed to fetch full product details for [$($existingProduct.Name)] to preserve actions. Actions may be lost during update. Error: $($_.Exception.Message)"
                            }
                        }
                        
                        # Now preserve all existing actions
                        if ($fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                            $currentProductInHelloID = $fullProductDetailsCache[$existingProduct.Code]
                            
                            if ($null -ne $currentProductInHelloID) {
                                $actionProperties = @('onRequest', 'onApprove', 'onDeny', 'onReturn', 'onWithdrawn')
                                foreach ($actionProperty in $actionProperties) {
                                    if (($currentProductInHelloID.$actionProperty | Measure-Object).Count -gt 0) {
                                        $updateBody | Add-Member -MemberType NoteProperty -Name $actionProperty -Value $currentProductInHelloID.$actionProperty -Force
                                    }
                                }
                            }
                        }
                    }
                    
                    # Store complete update instruction for processing section
                    $productUpdateInstructions[$existingProduct.Code] = @{
                        Product               = $existingProduct
                        UpdateBody            = $updateBody
                        UpdateReasons         = $updateReasons
                        HasPropertyChanges    = ($updateReasons -contains "Properties")
                        HasActionChanges      = ($updateReasons -contains "Actions")
                        HasAccessGroupChanges = ($updateReasons -contains "AccessGroups")
                        PropertyChanges       = if ($updateReasons -contains "Properties") {
                            ($productsWithPropertyChanges | Where-Object { $_.Product.Code -eq $existingProduct.Code }).ChangedProperties
                        }
                        else { $null }
                        ActionChanges         = if ($updateReasons -contains "Actions") {
                            ($productsWithActionUpdates | Where-Object { $_.Product.Code -eq $existingProduct.Code })
                        }
                        else { $null }
                        AccessGroupChanges    = if ($updateReasons -contains "AccessGroups") {
                            ($productsWithAccessGroupUpdates | Where-Object { $_.Product.Code -eq $existingProduct.Code }).Changes
                        }
                        else { $null }
                    }
                    
                    [void]$productsNeedingUpdate.Add($existingProduct)
                }
            }
            catch {
                # If we can't determine if update is needed, assume it is (safe approach)
                [void]$productsNeedingUpdate.Add($existingProduct)
            }
        }
    }
    
    # Check for resource owner group renames (independent of other updates)
    # This runs for ALL existing products, not just those needing updates
    if ($updateResourceOwnerGroupOnNameChange -eq $true -and $resourceOwnerMode -eq "Calculated" -and ($existingProducts | Measure-Object).Count -gt 0) {
        foreach ($existingProduct in $existingProducts) {
            try {
                # Get current product info from HelloID
                # Use cached full product details if available (has resource owner group info)
                # Otherwise fetch from basic product list (which may not have full details)
                $currentProductInHelloID = $null
                if ($fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                    $currentProductInHelloID = $fullProductDetailsCache[$existingProduct.Code]
                }
                else {
                    # Not in cache - need to fetch full product details to check resource owner group
                    $basicProductInfo = $helloIDSelfServiceProductsInScopeGrouped[$existingProduct.Code]
                    if ($basicProductInfo -is [System.Collections.IEnumerable] -and $basicProductInfo -isnot [string]) {
                        $basicProductInfo = $basicProductInfo | Select-Object -First 1
                    }
                    
                    if ($null -ne $basicProductInfo) {
                        try {
                            $getProductSplatParams = @{
                                Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($basicProductInfo.productId)"
                                Method  = 'GET'
                                Headers = $helloIDHeaders
                            }
                            $currentProductInHelloID = Invoke-HelloIDRestMethod @getProductSplatParams
                            
                            # Cache for later use
                            $fullProductDetailsCache[$existingProduct.Code] = $currentProductInHelloID
                        }
                        catch {
                            # Skip this product if we can't fetch details
                            continue
                        }
                    }
                }
                
                if ($null -ne $currentProductInHelloID -and $null -ne $currentProductInHelloID.resourceOwnerGroup -and -not[string]::IsNullOrEmpty($currentProductInHelloID.resourceOwnerGroup.name)) {
                    # Only check Local groups
                    if ($currentProductInHelloID.resourceOwnerGroup.name -like "Local/*") {
                        # Find corresponding source object
                        $correspondingSourceObject = $sourceObjectsInScopeGrouped[$currentProductInHelloID.code]
                        
                        if ($null -ne $correspondingSourceObject) {
                            # Calculate expected resource owner group name
                            $expectedResourceOwnerGroupName = Get-ResourceOwnerGroupName -SourceObjectDisplayName $correspondingSourceObject.DisplayName -IncludeSourcePrefix $true
                            
                            # Check if rename is needed
                            if ($currentProductInHelloID.resourceOwnerGroup.name -ne $expectedResourceOwnerGroupName) {
                                $updateStatistics.ResourceOwnerGroupRenames++
                                $productsWithResourceOwnerGroupRenames += [PSCustomObject]@{
                                    Product = $existingProduct
                                    OldName = $currentProductInHelloID.resourceOwnerGroup.name
                                    NewName = $expectedResourceOwnerGroupName
                                }
                            }
                        }
                    }
                }
            }
            catch {
                # Silently skip errors during rename detection
            }
        }
    }
    
    # Check for resource owner group deletes (only when products will be removed)
    if ($removeProductBehavior -eq "Remove" -and $removeResourceOwnerGroupWithProduct -eq $true -and ($obsoleteProducts | Measure-Object).Count -gt 0) {
        foreach ($obsoleteProduct in $obsoleteProducts) {
            try {
                # Check if product has a resource owner group
                if ($null -ne $obsoleteProduct.resourceOwnerGroup -and -not[string]::IsNullOrEmpty($obsoleteProduct.resourceOwnerGroup.name)) {
                    # Only count Local groups (not synced groups like from AzureAD)
                    if ($obsoleteProduct.resourceOwnerGroup.name -like "Local/*") {
                        $updateStatistics.ResourceOwnerGroupDeletes++
                        $productsWithResourceOwnerGroupDeletes += [PSCustomObject]@{
                            Product   = $obsoleteProduct
                            GroupName = $obsoleteProduct.resourceOwnerGroup.name
                        }
                    }
                }
            }
            catch {
                # Silently skip errors during delete detection
            }
        }
    }
    
    # Check if update threshold is exceeded based on products that actually need updates
    $updateThresholdExceeded = $false
    if (($overwriteExistingProduct -eq $true -or $overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true -or $accessGroupUpdateBehavior -ne "None") -and 
        $null -ne $updateThreshold -and ($productsNeedingUpdate | Measure-Object).Count -ge $updateThreshold) {
        $updateThresholdExceeded = $true
        if ($verboseLogging -eq $true) {
            Write-Verbose "Update threshold exceeded: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] products (with actual changes), but threshold is set to [$updateThreshold]"
        }
    }
}
catch {
    $ex = $PSItem
    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
        $errorObj = Resolve-HelloIDError -ErrorObject $ex
        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
    }
    else {
        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }
    Write-StatusMessage -Event "Error" -Message $warningMessage
    Write-SummaryMessage -Event "Failed" -Message $errorMessage
    exit
}

Write-StatusMessage -Event Information -Message "------[Summary]------"

Write-StatusMessage -Event Information -Message "Total source objects in scope [$(($sourceObjectsInScope | Measure-Object).Count)]"

if ($overwriteExistingProduct -eq $true -or $overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true -or $accessGroupUpdateBehavior -ne "None") {
    Write-StatusMessage -Event Information "Total HelloID Self service Product(s) already exist: [$(($existingProducts | Measure-Object).Count)] (of which [$(($productsNeedingUpdate | Measure-Object).Count)] need(s) update)"
    
    # Show detailed breakdown of why products need updates
    if (($productsNeedingUpdate | Measure-Object).Count -gt 0) {
        Write-StatusMessage -Event Information "  Update reasons breakdown:"
        
        # Property changes
        if ($updateStatistics.PropertyUpdates -gt 0) {
            Write-StatusMessage -Event Information "    - [$($updateStatistics.PropertyUpdates)] product(s) with property changes detected"
            
            # Show which properties are changing (if specific properties configured)
            if (($productPropertiesToUpdate | Measure-Object).Count -gt 0 -and $updateStatistics.ChangedProperties.Count -gt 0) {
                $propertyChangeSummary = ($updateStatistics.ChangedProperties.GetEnumerator() | Sort-Object -Property Value -Descending | ForEach-Object { "$($_.Key): $($_.Value)" }) -join ', '
                Write-StatusMessage -Event Information "      Properties: $propertyChangeSummary"
            }
            
            # Show details if verbose logging enabled
            if ($verboseLogging -eq $true -and ($productsWithPropertyChanges | Measure-Object).Count -gt 0) {
                foreach ($productInfo in $productsWithPropertyChanges) {
                    $product = $productInfo.Product
                    $changedProps = $productInfo.ChangedProperties
                    
                    Write-StatusMessage -Event Information "      Product: [$($product.Name)] (Code: [$($product.Code)])"
                    
                    if (($changedProps | Measure-Object).Count -eq 0) {
                        Write-StatusMessage -Event Information "        All properties will be overwritten (no specific properties configured)"
                    }
                    else {
                        foreach ($propInfo in $changedProps) {
                            # Format values for readability
                            $oldValueDisplay = if ($null -eq $propInfo.OldValue) { "<null>" } 
                            elseif ([string]::IsNullOrWhiteSpace($propInfo.OldValue)) { "<empty>" }
                            elseif ($propInfo.OldValue.ToString().Length -gt 100) { "$($propInfo.OldValue.ToString().Substring(0, 97))..." }
                            else { $propInfo.OldValue }
                            
                            $newValueDisplay = if ($null -eq $propInfo.NewValue) { "<null>" }
                            elseif ([string]::IsNullOrWhiteSpace($propInfo.NewValue)) { "<empty>" }
                            elseif ($propInfo.NewValue.ToString().Length -gt 100) { "$($propInfo.NewValue.ToString().Substring(0, 97))..." }
                            else { $propInfo.NewValue }
                            
                            Write-StatusMessage -Event Information "        [$($propInfo.PropertyName)]: [$oldValueDisplay] -> [$newValueDisplay]"
                        }
                    }
                }
            }
        }
        
        # Action updates - separate line per type
        if ($updateStatistics.OverwriteActions -gt 0) {
            Write-StatusMessage -Event Information "    - [$($updateStatistics.OverwriteActions)] product(s) will have existing actions overwritten"
            
            # Show details if verbose logging enabled
            if ($verboseLogging -eq $true -and ($productsWithActionUpdates | Measure-Object).Count -gt 0) {
                foreach ($productInfo in $productsWithActionUpdates | Where-Object { ($_.ActionsToOverwrite | Measure-Object).Count -gt 0 }) {
                    $product = $productInfo.Product
                    Write-StatusMessage -Event Information "      Product: [$($product.Name)] (Code: [$($product.Code)])"
                    
                    # Show actions that will be overwritten (same name, script will be updated)
                    Write-StatusMessage -Event Information "        Actions to overwrite:"
                    $groupedOverwrite = $productInfo.ActionsToOverwrite | Group-Object -Property Type
                    foreach ($group in $groupedOverwrite) {
                        $actionNames = ($group.Group | ForEach-Object { $_.Name }) -join ', '
                        Write-StatusMessage -Event Information "          [$($group.Name)]: $actionNames"
                    }
                }
            }
        }
        
        if ($updateStatistics.AddMissingActions -gt 0) {
            Write-StatusMessage -Event Information "    - [$($updateStatistics.AddMissingActions)] product(s) will have missing actions added"
            
            # Show details if verbose logging enabled
            if ($verboseLogging -eq $true -and ($productsWithActionUpdates | Measure-Object).Count -gt 0) {
                foreach ($productInfo in $productsWithActionUpdates | Where-Object { ($_.ActionsToAdd | Measure-Object).Count -gt 0 }) {
                    $product = $productInfo.Product
                    Write-StatusMessage -Event Information "      Product: [$($product.Name)] (Code: [$($product.Code)])"
                    
                    # Show only the actions that will actually be added
                    Write-StatusMessage -Event Information "        Actions to add:"
                    $groupedToAdd = $productInfo.ActionsToAdd | Group-Object -Property Type
                    foreach ($group in $groupedToAdd) {
                        $actionNames = ($group.Group | ForEach-Object { $_.Name }) -join ', '
                        Write-StatusMessage -Event Information "          [$($group.Name)]: $actionNames"
                    }
                }
            }
        }
        
        if ($updateStatistics.RemoveUnconfiguredActions -gt 0) {
            Write-StatusMessage -Event Information "    - [$($updateStatistics.RemoveUnconfiguredActions)] product(s) will have unconfigured actions removed"
            
            # Show details if verbose logging enabled
            if ($verboseLogging -eq $true -and ($productsWithActionUpdates | Measure-Object).Count -gt 0) {
                foreach ($productInfo in $productsWithActionUpdates | Where-Object { ($_.ActionsToRemove | Measure-Object).Count -gt 0 }) {
                    $product = $productInfo.Product
                    Write-StatusMessage -Event Information "      Product: [$($product.Name)] (Code: [$($product.Code)])"
                    
                    # Show only the actions that will actually be removed
                    Write-StatusMessage -Event Information "        Actions to remove:"
                    $groupedToRemove = $productInfo.ActionsToRemove | Group-Object -Property Type
                    foreach ($group in $groupedToRemove) {
                        $actionNames = ($group.Group | ForEach-Object { $_.Name }) -join ', '
                        Write-StatusMessage -Event Information "          [$($group.Name)]: $actionNames"
                    }
                }
            }
        }
        
        # Access group updates
        if ($updateStatistics.AccessGroupUpdates -gt 0) {
            $mode = if ($accessGroupUpdateBehavior -eq "Replace") { "Replace" } else { "Add" }
            Write-StatusMessage -Event Information "    - [$($updateStatistics.AccessGroupUpdates)] product(s) will have access groups updated (mode: $mode)"
            
            # Show details if verbose logging enabled
            if ($verboseLogging -eq $true -and ($productsWithAccessGroupUpdates | Measure-Object).Count -gt 0) {
                foreach ($productInfo in $productsWithAccessGroupUpdates) {
                    Write-StatusMessage -Event Information "      Product: [$($productInfo.Product.Name)] (Code: [$($productInfo.Product.Code)])"
                    
                    # Show groups to add
                    if (($productInfo.Changes.ToAdd | Measure-Object).Count -gt 0) {
                        Write-StatusMessage -Event Information "        Groups to add:"
                        foreach ($group in $productInfo.Changes.ToAdd) {
                            Write-StatusMessage -Event Information "          - $($group.name)"
                        }
                    }
                    
                    # Show groups to remove (only for Replace mode)
                    if (($productInfo.Changes.ToRemove | Measure-Object).Count -gt 0) {
                        Write-StatusMessage -Event Information "        Groups to remove:"
                        foreach ($group in $productInfo.Changes.ToRemove) {
                            Write-StatusMessage -Event Information "          - $($group.name)"
                        }
                    }
                }
            }
        }
    }
    
    # Show configuration details
    Write-StatusMessage -Event Information "  Update configuration:"
    if ($overwriteExistingProduct -eq $true -and ($productPropertiesToUpdate | Measure-Object).Count -gt 0) {
        $propertiesToUpdateString = ($productPropertiesToUpdate | ForEach-Object { $_ }) -join ', '
        Write-StatusMessage -Event Information "    - Overwrite Properties: $propertiesToUpdateString"
    }
    elseif ($overwriteExistingProduct -eq $true) {
        Write-StatusMessage -Event Information "    - Overwrite Properties: All non-action properties"
    }
    
    if ($overwriteExistingProductAction -eq $true -or $addMissingProductAction -eq $true -or $removeUnconfiguredActions -eq $true) {
        $actionUpdateMessage = @()
        if ($overwriteExistingProductAction -eq $true) { $actionUpdateMessage += "Overwrite" }
        if ($addMissingProductAction -eq $true) { $actionUpdateMessage += "Add missing" }
        if ($removeUnconfiguredActions -eq $true) { $actionUpdateMessage += "Remove unconfigured" }
        $actionUpdateString = $actionUpdateMessage -join ', '
        Write-StatusMessage -Event Information "    - Actions: $actionUpdateString"
    }
    
    if ($accessGroupUpdateBehavior -ne "None") {
        Write-StatusMessage -Event Information "    - Access Groups: $accessGroupUpdateBehavior"
    }
}
else {
    Write-StatusMessage -Event Information -Message "Total HelloID Self service Product(s) already exist (and won't be changed) [$(($existingProducts | Measure-Object).Count)]"
}

# Show resource owner group rename information (independent of product updates)
if ($updateResourceOwnerGroupOnNameChange -eq $true -and $resourceOwnerMode -eq "Calculated") {
    if ($updateStatistics.ResourceOwnerGroupRenames -gt 0) {
        Write-StatusMessage -Event Information "Resource Owner Group Renames: [$($updateStatistics.ResourceOwnerGroupRenames)] group(s) will be renamed (name change detected)"
        
        # Show details if verbose logging enabled
        if ($verboseLogging -eq $true -and ($productsWithResourceOwnerGroupRenames | Measure-Object).Count -gt 0) {
            foreach ($productInfo in $productsWithResourceOwnerGroupRenames) {
                Write-StatusMessage -Event Information "  Product: [$($productInfo.Product.Name)] (Code: [$($productInfo.Product.Code)])"
                Write-StatusMessage -Event Information "    [$($productInfo.OldName)] -> [$($productInfo.NewName)]"
            }
        }
    }
    else {
        Write-StatusMessage -Event Information "Resource Owner Group Rename: Enabled, but no name changes detected"
    }
}

# Show resource owner group rename setting (independent of product updates)
if ($updateResourceOwnerGroupOnNameChange -eq $false -and $resourceOwnerMode -eq "Calculated") {
    Write-StatusMessage -Event Information "Resource Owner Group Rename: Disabled (groups will not be renamed when source object names change)"
}

Write-StatusMessage -Event Information -Message "Total HelloID Self service Product(s) to create [$(($newProducts | Measure-Object).Count)]"

# Show additional statistics about product removes and related actions
if ($removeProductBehavior -eq "Remove") {
    Write-StatusMessage -Event Information "Total HelloID Self service Product(s) to remove [$(($obsoleteProducts | Measure-Object).Count)]"
    
    if ($removeResourceOwnerGroupWithProduct -eq $true -and $updateStatistics.ResourceOwnerGroupDeletes -gt 0) {
        Write-StatusMessage -Event Information "  - [$($updateStatistics.ResourceOwnerGroupDeletes)] resource owner group(s) will be deleted with products"
        
        # Show details if verbose logging enabled
        if ($verboseLogging -eq $true -and ($productsWithResourceOwnerGroupDeletes | Measure-Object).Count -gt 0) {
            foreach ($productInfo in $productsWithResourceOwnerGroupDeletes) {
                Write-StatusMessage -Event Information "    Product: [$($productInfo.Product.Name)] (Code: [$($productInfo.Product.code)])"
                Write-StatusMessage -Event Information "      Resource owner group: [$($productInfo.GroupName)]"
            }
        }
    }
}
elseif ($removeProductBehavior -eq "Disable") {
    Write-StatusMessage -Event Information "Total HelloID Self service Product(s) to disable [$(($obsoleteProducts | Measure-Object).Count)]"
}
else {
    Write-StatusMessage -Event Information "Total obsolete HelloID Self service Product(s) (no action will be taken) [$(($obsoleteProducts | Measure-Object).Count)]"
}

Write-StatusMessage -Event Information -Message "------[Processing]------------------"
try {
    $productCreatesSuccess = 0
    $productCreatesError = 0
    $resourceOwnerGroupRenamesSuccess = 0
    $resourceOwnerGroupRenamesError = 0
    
    # Check if create threshold is exceeded
    $createThresholdExceeded = $false
    if ($null -ne $createThreshold -and ($newProducts | Measure-Object).Count -ge $createThreshold) {
        $createThresholdExceeded = $true
        if ($verboseLogging -eq $true) {
            Write-Verbose "Create threshold exceeded: Would create [$(($newProducts | Measure-Object).Count)] products, but threshold is set to [$createThreshold]"
        }
    }
    
    # Only process products if threshold is not exceeded, or if verbose logging is enabled (for logging skipped products)
    $actionMessage = "creating [$(($newProducts | Measure-Object).Count)] HelloID Self service Products"
    if ($createThresholdExceeded -eq $false -or $verboseLogging -eq $true) {
        foreach ($newProduct in $newProducts) {
            # Skip creation if threshold is exceeded (only reached when verbose logging is enabled)
            if ($createThresholdExceeded -eq $true) {
                if ($verboseLogging -eq $true) {
                    Write-Verbose "Skipping creation of product [$($newProduct.Name)] - create threshold exceeded"
                }
                continue
            }
            try {
                # Create HelloID Self service Product
                $actionMessage = "creating HelloID Self service Product [$($newProduct.name)]"
                # Create custom productbody object
                $createHelloIDSelfServiceProductBody = [PSCustomObject]@{}

                # Copy product properties into productbody object (exclude accessGroups - managed separately)
                $newProduct.psobject.properties | ForEach-Object {
                    if ($_.Name -ne "accessGroups") {
                        $createHelloIDSelfServiceProductBody | Add-Member -MemberType NoteProperty -Name $_.Name -Value $_.Value
                    }
                }
                
                $createHelloIDProductSplatParams = @{
                    Uri     = "$($helloIDPortalBaseUrl)/api/v1/products"
                    Method  = 'POST'
                    Headers = $helloIDHeaders
                    Body    = ($createHelloIDSelfServiceProductBody | ConvertTo-Json -Depth 10)
                }

                if ($dryRun -eq $false) {
                    $createdHelloIDSelfServiceProduct = Invoke-HelloIDRestMethod @createHelloIDProductSplatParams

                    if ($verboseLogging -eq $true) {
                        Write-Verbose "Successfully created HelloID Self service Product [$($createHelloIDSelfServiceProductBody.Name)]"
                    }

                    # Add access groups via separate API calls
                    $actionMessage = "linking access groups to created product [$($createHelloIDSelfServiceProductBody.Name)]"
                    if (($newProduct.accessGroups | Measure-Object).Count -gt 0) {
                        $groupLinkSuccess = 0
                        $groupLinkError = 0
                        
                        foreach ($accessGroup in $newProduct.accessGroups) {
                            $actionMessage = "linking access group [$($accessGroup.name)] to created product [$($createHelloIDSelfServiceProductBody.Name)]"
                            try {
                                $linkAccessGroupToProductBody = [PSCustomObject]@{
                                    groupGuid = $accessGroup.id
                                }
                                
                                $linkAccessGroupToProductSplatParams = @{
                                    Uri     = "$($helloIDPortalBaseUrl)/api/v1/selfserviceproducts/$($createdHelloIDSelfServiceProduct.productId)/groups"
                                    Method  = 'POST'
                                    Headers = $helloIDHeaders
                                    Body    = ($linkAccessGroupToProductBody | ConvertTo-Json -Depth 10)
                                }

                                $linkedAccessGroupToProduct = Invoke-HelloIDRestMethod @linkAccessGroupToProductSplatParams
                                $groupLinkSuccess++
                                
                                if ($verboseLogging -eq $true) {
                                    Write-Verbose "Successfully linked access group [$($accessGroup.name)] to product [$($createHelloIDSelfServiceProductBody.Name)]"
                                }
                            }
                            catch {
                                $groupLinkError++

                                if ($verboseLogging -eq $true) {
                                    $ex = $PSItem
                                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                                    }
                                    else {
                                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                                    }
                                    Write-Verbose $warningMessage
                                    Write-Verbose $errorMessage
                                }
                            }
                        }
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Linked $groupLinkSuccess of $(($newProduct.accessGroups | Measure-Object).Count) access group(s) to product [$($createHelloIDSelfServiceProductBody.Name)]"
                        }
                    }
                }
                else {
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "DryRun: Would create HelloID Self service Product [$($createHelloIDSelfServiceProductBody.name)]"
                        if (($newProduct.accessGroups | Measure-Object).Count -gt 0) {
                            Write-Verbose "DryRun: Would link $(($newProduct.accessGroups | Measure-Object).Count) access group(s) to product"
                        }
                    }
                }
                $productCreatesSuccess++
            }
            catch {
                $productCreatesError++
                    
                if ($verboseLogging -eq $true) {
                    $ex = $PSItem
                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                    }
                    else {
                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                    }
                    Write-Verbose $warningMessage
                    Write-Verbose $errorMessage
                }
                    
                # Skip this product and continue with next
                continue
            }
        }
    }
    if ($dryRun -eq $false) {
        if ($createThresholdExceeded -eq $false -and ($productCreatesSuccess -ge 1 -or $productCreatesError -ge 1)) {
            Write-StatusMessage -Event Information -Message "Created HelloID Self service Products. Success: $($productCreatesSuccess). Error: $($productCreatesError)"
            Write-SummaryMessage -Event Information -Message "Created HelloID Self service Products. Success: $($productCreatesSuccess). Error: $($productCreatesError)"
        }
    }
    else {
        if ($createThresholdExceeded -eq $false) {
            Write-StatusMessage -Event Warning -Message "DryRun: Would create [$(($newProducts | Measure-Object).Count)] HelloID Self service Products"
            Write-SummaryMessage -Event Warning -Message "DryRun: Would create [$(($newProducts | Measure-Object).Count)] HelloID Self service Products"
        }
    }

    $productRemovesSuccess = 0
    $productRemovesError = 0
    $productDisablesSuccess = 0
    $productDisablesError = 0
    $productDisablesSkipped = 0
    $resourceOwnerGroupRemovesSuccess = 0
    $resourceOwnerGroupRemovesError = 0

    # Check if remove threshold is exceeded (only when removeProductBehavior is not 'None')
    $obsoleteProductThresholdExceeded = $false
    if ($removeProductBehavior -ne "None" -and $null -ne $removeThreshold -and ($obsoleteProducts | Measure-Object).Count -ge $removeThreshold) {
        $obsoleteProductThresholdExceeded = $true
        if ($verboseLogging -eq $true) {
            Write-Verbose "Remove threshold exceeded: Would $($removeProductBehavior) [$(($obsoleteProducts | Measure-Object).Count)] products, but threshold is set to [$removeThreshold]"
        }
    }
    
    # Only process products if threshold is not exceeded, or if verbose logging is enabled (for logging skipped products)
    $actionMessage = "processing obsolete HelloID Self service Products"
    if ($obsoleteProductThresholdExceeded -eq $false -or $verboseLogging -eq $true) {
        foreach ($obsoleteProduct in $obsoleteProducts) {
            $actionMessage = "processing obsolete product [$($obsoleteProduct.Name)]"
            # Skip remove/disable if threshold is exceeded (only reached when verbose logging is enabled)
            if ($obsoleteProductThresholdExceeded -eq $true) {
                if ($verboseLogging -eq $true) {
                    Write-Verbose "Skipping $($removeProductBehavior) of product [$($obsoleteProduct.Name)] - remove threshold exceeded"
                }
                continue
            }
            
            if ($removeProductBehavior -eq "Remove") {
                # Remove HelloID Self service Product
                $actionMessage = "removing HelloID Self service Product [$($obsoleteProduct.Name)]"
                try {
                    $deleteProductSplatParams = @{
                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($obsoleteProduct.productId)"
                        Method  = 'DELETE'
                        Headers = $helloIDHeaders
                    }

                    if ($dryRun -eq $false) {
                        $deletedHelloIDSelfServiceProduct = Invoke-HelloIDRestMethod @deleteProductSplatParams                
        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Successfully removed HelloID Self service Product [$($obsoleteProduct.Name)]"
                        }
                        $productRemovesSuccess++
                        
                        # Remove resource owner group
                        if ($removeResourceOwnerGroupWithProduct -eq $true) {
                            $actionMessage = "removing resource owner group for product [$($obsoleteProduct.Name)]"
                            try {
                                $deleteResourceOwnerGroupSplatParams = @{
                                    Uri     = "$($helloIDPortalBaseUrl)/api/v1/groups/$($obsoleteProduct.resourceOwnerGroup.id)"
                                    Method  = 'DELETE'
                                    Headers = $helloIDHeaders
                                }
                                
                                $deletedGroup = Invoke-HelloIDRestMethod @deleteResourceOwnerGroupSplatParams
                                $resourceOwnerGroupRemovesSuccess++
                                
                                if ($verboseLogging -eq $true) {
                                    Write-Verbose "Successfully removed resource owner group [$($obsoleteProduct.resourceOwnerGroup.id)]"
                                }
                            }
                            catch {
                                $resourceOwnerGroupRemovesError++
                                
                                if ($verboseLogging -eq $true) {
                                    $ex = $PSItem
                                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                                    }
                                    else {
                                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                                    }
                                    Write-Verbose $warningMessage
                                    Write-Verbose $errorMessage
                                }
                            }
                        }
                    }
                    else {
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "DryRun: Would remove HelloID Self service Product [$($obsoleteProduct.Name)]"
                            if ($removeResourceOwnerGroupWithProduct -eq $true) {
                                Write-Verbose "DryRun: Would also remove resource owner group [$($obsoleteProduct.resourceOwnerGroup.id)]"
                            }
                        }
                    }
                }
                catch {
                    $productRemovesError++
                    
                    if ($verboseLogging -eq $true) {
                        $ex = $PSItem
                        if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                            $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                            $errorObj = Resolve-HelloIDError -ErrorObject $ex
                            $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                            $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                        }
                        else {
                            $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                            $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                        }
                        Write-Verbose $warningMessage
                        Write-Verbose $errorMessage
                    }
                    
                    # Skip this product and continue with next
                    continue
                }
            }
            elseif ($removeProductBehavior -eq "Disable") {
                # Disable HelloID Self service Product
                $actionMessage = "disabling HelloID Self service Product [$($obsoleteProduct.Name)]"
                try {
                    # Check if product is already disabled
                    if ($obsoleteProduct.Visibility -eq "Disabled") {
                        $productDisablesSkipped++
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Product [$($obsoleteProduct.Name)] is already disabled - skipping"
                        }
                        continue
                    }
                    
                    # Create custom productbody object
                    $disableHelloIDSelfServiceProductBody = [PSCustomObject]@{}

                    # Copy product properties into productbody object (all but the properties that aren't supported when updating a HelloID Self service Product)
                    $obsoleteProduct.psobject.properties | ForEach-Object {
                        $disableHelloIDSelfServiceProductBody | Add-Member -MemberType NoteProperty -Name $_.Name -Value $_.Value
                    }

                    # Set Visibility to Disabled in product productbody object
                    $disableHelloIDSelfServiceProductBody.Visibility = "Disabled"

                    $disableProductSplatParams = @{
                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/products"
                        Method  = 'POST'
                        Headers = $helloIDHeaders
                        Body    = ($disableHelloIDSelfServiceProductBody | ConvertTo-Json -Depth 10)
                    }
                    if ($dryRun -eq $false) {
                        $disableHelloIDSelfServiceProduct = Invoke-HelloIDRestMethod @disableProductSplatParams

                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Successfully disabled HelloID Self service Product [$($obsoleteProduct.Name)]"
                        }
                        $productDisablesSuccess++
                    }
                    else {
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "DryRun: Would disable HelloID Self service Product [$($obsoleteProduct.Name)]"
                        }
                    }
                }
                catch {
                    $productDisablesError++
                    
                    if ($verboseLogging -eq $true) {
                        $ex = $PSItem
                        if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                            $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                            $errorObj = Resolve-HelloIDError -ErrorObject $ex
                            $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                            $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                        }
                        else {
                            $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                            $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                        }
                        Write-Verbose $warningMessage
                        Write-Verbose $errorMessage
                    }
                    
                    # Skip this product and continue with next
                    continue
                }
            }
        }
        if ($removeProductBehavior -eq "Remove") {
            if ($dryRun -eq $false) {
                if ($obsoleteProductThresholdExceeded -eq $false -and ($productRemovesSuccess -ge 1 -or $productRemoveserror -ge 1)) {
                    Write-StatusMessage -Event Information -Message "Removed HelloID Self service Products. Success: $($productRemovesSuccess). Error: $($productRemoveserror)"
                    Write-SummaryMessage -Event Information -Message "Removed HelloID Self service Products. Success: $($productRemovesSuccess). Error: $($productRemoveserror)"
                }
                
                # Show resource owner group removal results
                if ($removeResourceOwnerGroupWithProduct -eq $true -and ($resourceOwnerGroupRemovesSuccess -ge 1 -or $resourceOwnerGroupRemovesError -ge 1)) {
                    Write-StatusMessage -Event Information -Message "Removed Resource Owner Groups. Success: $($resourceOwnerGroupRemovesSuccess). Error: $($resourceOwnerGroupRemovesError)"
                    Write-SummaryMessage -Event Information -Message "Removed Resource Owner Groups. Success: $($resourceOwnerGroupRemovesSuccess). Error: $($resourceOwnerGroupRemovesError)"
                }
            }
            else {
                if ($obsoleteProductThresholdExceeded -eq $false) {
                    Write-StatusMessage -Event Warning -Message "DryRun: Would remove [$(($obsoleteProducts | Measure-Object).Count)] HelloID Self service Products"
                    Write-SummaryMessage -Event Warning -Message "DryRun: Would remove [$(($obsoleteProducts | Measure-Object).Count)] HelloID Self service Products"
                }
            }
        }
        elseif ($removeProductBehavior -eq "Disable") {
            if ($dryRun -eq $false) {
                if ($obsoleteProductThresholdExceeded -eq $false -and ($productDisablesSuccess -ge 1 -or $productDisablesError -ge 1)) {
                    Write-StatusMessage -Event Information -Message "Disabled HelloID Self service Products. Success: $($productDisablesSuccess). Error: $($productDisablesError). Skipped (already disabled): $($productDisablesSkipped)"
                    Write-SummaryMessage -Event Information -Message "Disabled HelloID Self service Products. Success: $($productDisablesSuccess). Error: $($productDisablesError). Skipped (already disabled): $($productDisablesSkipped)"
                }
                elseif ($obsoleteProductThresholdExceeded -eq $false -and $productDisablesSkipped -ge 1) {
                    Write-StatusMessage -Event Information -Message "All obsolete products already disabled. Skipped: $($productDisablesSkipped)"
                    Write-SummaryMessage -Event Information -Message "All obsolete products already disabled. Skipped: $($productDisablesSkipped)"
                }
            }
            else {
                if ($obsoleteProductThresholdExceeded -eq $false) {
                    Write-StatusMessage -Event Warning -Message "DryRun: Would disable [$(($obsoleteProducts | Measure-Object).Count)] HelloID Self service Products"
                    Write-SummaryMessage -Event Warning -Message "DryRun: Would disable [$(($obsoleteProducts | Measure-Object).Count)] HelloID Self service Products"
                }
            }
        }
        else {
            # $removeProductBehavior = "None" - no action taken
            Write-StatusMessage -Event Information -Message "Skipped [$(($obsoleteProducts | Measure-Object).Count)] obsolete HelloID Self service Products (removeProductBehavior is set to 'None')"
            Write-SummaryMessage -Event Information -Message "Skipped [$(($obsoleteProducts | Measure-Object).Count)] obsolete HelloID Self service Products (removeProductBehavior is set to 'None')"
        }
    }

    $productUpdatesSuccess = 0
    $productUpdatesError = 0
    $productUpdatesSkipped = 0
    $productPropertiesUpdatedCount = 0
    $productActionsUpdatedCount = 0
    $productAccessGroupsUpdatedCount = 0
    
    # Process products that need updates (already calculated in calculations section)
    # Only process if threshold is not exceeded, or if verbose logging is enabled (for logging skipped products)
    $actionMessage = "processing existing HelloID Self service Products for update"
    if ($updateThresholdExceeded -eq $false -or $verboseLogging -eq $true) {
        foreach ($existingProduct in $productsNeedingUpdate) {
            $actionMessage = "processing product [$($existingProduct.name)] for update"
            # Skip update if threshold is exceeded (only reached when verbose logging is enabled)
            if ($updateThresholdExceeded -eq $true) {
                if ($verboseLogging -eq $true) {
                    Write-Verbose "Skipping update of product [$($existingProduct.Name)] - update threshold exceeded"
                }
                $productUpdatesSkipped++
                continue
            }
            try {
                # Get basic product info from grouped list
                $basicProductInfo = $null
                $basicProductInfo = $helloIDSelfServiceProductsInScopeGrouped[$existingProduct.Code]
                
                # If it's a collection, take the first item
                if ($basicProductInfo -is [System.Collections.IEnumerable] -and $basicProductInfo -isnot [string]) {
                    $basicProductInfo = $basicProductInfo | Select-Object -First 1
                }
            
                # Fetch full product details if needed (for actions or resource owner group rename)
                $currentProductInHelloID = $null
                if ($null -ne $basicProductInfo -and (
                        $overwriteExistingProductAction -eq $true -or 
                        $addMissingProductAction -eq $true -or 
                        $removeUnconfiguredActions -eq $true -or 
                        ($updateResourceOwnerGroupOnNameChange -eq $true -and $resourceOwnerMode -eq "Calculated")
                    )) {
                    
                    # Check if we already have full product details in cache (from calculations section)
                    if ($fullProductDetailsCache.ContainsKey($existingProduct.Code)) {
                        $currentProductInHelloID = $fullProductDetailsCache[$existingProduct.Code]
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Using cached full product details for [$($currentProductInHelloID.name)]"
                        }
                    }
                    else {
                        # Not in cache - fetch from API
                        $actionMessage = "retrieving full product details for product [$($existingProduct.name)]"
                        try {
                            $getProductSplatParams = @{
                                Uri     = "$($helloIDPortalBaseUrl)/api/v1/products/$($basicProductInfo.productId)"
                                Method  = 'GET'
                                Headers = $helloIDHeaders
                            }
                            $currentProductInHelloID = Invoke-HelloIDRestMethod @getProductSplatParams
                        
                            if ($verboseLogging -eq $true) {
                                Write-Verbose "Successfully retrieved full product details for [$($currentProductInHelloID.name)]"
                            }
                        }
                        catch {
                            $productUpdatesError++
                            
                            if ($verboseLogging -eq $true) {
                                $ex = $PSItem
                                if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                    $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                    $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                    $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                    $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                                }
                                else {
                                    $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                    $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                                }
                                Write-Verbose $warningMessage
                                Write-Verbose $errorMessage
                            }
                            
                            # Skip this product and continue with next
                            continue
                        }
                    }
                }
                # Update Resource Owner Group name if product name has changed (independent of other updates)
                # Only applies when $resourceOwnerMode = "Calculated"
                if ($updateResourceOwnerGroupOnNameChange -eq $true -and $resourceOwnerMode -eq "Calculated" -and $null -ne $currentProductInHelloID) {
                    $actionMessage = "checking if resource owner group needs to be renamed for product [$($existingProduct.name)]"
                    try {
                        # Get resource owner group info from existing product
                        $currentResourceOwnerGroup = $currentProductInHelloID.resourceOwnerGroup
                    
                        if ($null -ne $currentResourceOwnerGroup -and -not[string]::IsNullOrEmpty($currentResourceOwnerGroup.name)) {
                            # Only rename if it's a Local group (check if name starts with "Local/")
                            if ($currentResourceOwnerGroup.name -like "Local/*") {
                                # Find the corresponding source object for this product (based on product code) using indexed lookup (O(1) performance)
                                $correspondingSourceObject = $sourceObjectsInScopeGrouped[$currentProductInHelloID.code]
                            
                                if ($null -ne $correspondingSourceObject) {
                                    # Calculate expected resource owner group name using helper function
                                    $expectedResourceOwnerGroupName = Get-ResourceOwnerGroupName -SourceObjectDisplayName $correspondingSourceObject.DisplayName -IncludeSourcePrefix $true
                                }
                                else {
                                    # Could not find corresponding source object - skip rename
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "Could not find corresponding source object for product [$($currentProductInHelloID.name)] - skipping resource owner group rename"
                                    }
                                    continue
                                }
                            
                                # Check if the current group name differs from expected name
                                if ($currentResourceOwnerGroup.name -ne $expectedResourceOwnerGroupName) {
                                    $actionMessage = "renaming resource owner group from [$($currentResourceOwnerGroup.name)] to [$expectedResourceOwnerGroupName] for product [$($existingProduct.name)]"
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "Resource owner group name changed from [$($currentResourceOwnerGroup.name)] to [$expectedResourceOwnerGroupName] for product [$($existingProduct.name)]"
                                        Write-Verbose "Will rename resource owner group"
                                    }
                                
                                    # Calculate new group name using helper function (without source prefix for API)
                                    $newResourceOwnerGroupName = Get-ResourceOwnerGroupName -SourceObjectDisplayName $correspondingSourceObject.DisplayName -IncludeSourcePrefix $false
                                
                                    # Update the group name
                                    $updateGroupBody = @{
                                        Name = $newResourceOwnerGroupName
                                    }
                                
                                    $updateResourceOwnerGroupSplatParams = @{
                                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/groups/$($currentResourceOwnerGroup.id)"
                                        Method  = 'PUT'
                                        Headers = $helloIDHeaders
                                        Body    = ($updateGroupBody | ConvertTo-Json -Depth 10)
                                    }
                                
                                    if ($dryRun -eq $false) {
                                        $updatedResourceOwnerGroup = Invoke-HelloIDRestMethod @updateResourceOwnerGroupSplatParams
                                        $resourceOwnerGroupRenamesSuccess++
                                    
                                        if ($verboseLogging -eq $true) {
                                            Write-Verbose "Successfully renamed resource owner group from [$($currentResourceOwnerGroup.name)] to [$expectedResourceOwnerGroupName]"
                                        }
                                    }
                                    else {
                                        if ($verboseLogging -eq $true) {
                                            Write-Verbose "DryRun: Would rename resource owner group from [$($currentResourceOwnerGroup.name)] to [$expectedResourceOwnerGroupName]"
                                        }
                                    }
                                }
                            }
                            else {
                                if ($verboseLogging -eq $true) {
                                    Write-Verbose "Resource owner group [$($currentResourceOwnerGroup.name)] is not a Local group - skipping rename"
                                }
                            }
                        }
                    }
                    catch {
                        $resourceOwnerGroupRenamesError++
                    
                        if ($verboseLogging -eq $true) {
                            $ex = $PSItem
                            if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                            }
                            else {
                                $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                            }
                            Write-Verbose $warningMessage
                            Write-Verbose $errorMessage
                        }
                    }
                }

                # Get pre-calculated update instruction from calculations section
                $updateInstruction = $productUpdateInstructions[$existingProduct.Code]
                
                if ($null -eq $updateInstruction) {
                    # No update instruction found - skip this product
                    $productUpdatesSkipped++
                    
                    if ($verboseLogging -eq $true) {
                        Write-Verbose "No update instruction found for product [$($existingProduct.Name)] - skipping"
                    }
                    continue
                }
                
                # Execute updates based on pre-calculated instruction
                $actionMessage = "executing updates for product [$($existingProduct.name)]"
                
                # Execute product update if property or action changes
                if ($updateInstruction.HasPropertyChanges -or $updateInstruction.HasActionChanges) {
                    $actionMessage = "updating HelloID Self service Product [$($existingProduct.name)]"
                    $updateSplatParams = @{
                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/products"
                        Method  = 'POST'
                        Headers = $helloIDHeaders
                        Body    = ($updateInstruction.UpdateBody | ConvertTo-Json -Depth 10)
                    }
                    
                    if ($dryRun -eq $false) {
                        $updatedProduct = Invoke-HelloIDRestMethod @updateSplatParams
                        $productUpdatesSuccess++
                        
                        if ($updateInstruction.HasPropertyChanges) {
                            $productPropertiesUpdatedCount++
                        }
                        if ($updateInstruction.HasActionChanges) {
                            $productActionsUpdatedCount++
                        }
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Successfully updated HelloID Self service Product [$($existingProduct.name)]"
                        }
                    }
                    else {
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "DryRun: Would update HelloID Self service Product [$($existingProduct.name)]"
                        }
                    }
                }
                
                # Execute access group changes if configured
                if ($updateInstruction.HasAccessGroupChanges) {
                    $changes = $updateInstruction.AccessGroupChanges
                    $groupsModified = $false
                    
                    # Remove groups
                    if (($changes.ToRemove | Measure-Object).Count -gt 0) {
                        $groupUnlinkSuccess = 0
                        $groupUnlinkError = 0
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Removing $(($changes.ToRemove | Measure-Object).Count) group(s) from product [$($existingProduct.name)]"
                        }
                        
                        foreach ($groupToRemove in $changes.ToRemove) {
                            $actionMessage = "unlinking access group [$($groupToRemove.name)] from product [$($existingProduct.name)]"
                            try {
                                if ($dryRun -eq $false) {
                                    $unlinkSplatParams = @{
                                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/selfserviceproducts/$($basicProductInfo.productId)/groups/$($groupToRemove.id)"
                                        Method  = 'DELETE'
                                        Headers = $helloIDHeaders
                                    }
                                    $null = Invoke-HelloIDRestMethod @unlinkSplatParams
                                    $groupUnlinkSuccess++
                                    
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "Successfully unlinked access group [$($groupToRemove.name)] from product [$($existingProduct.name)]"
                                    }
                                }
                                else {
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "DryRun: Would unlink access group [$($groupToRemove.name)] from product [$($existingProduct.name)]"
                                    }
                                }
                            }
                            catch {
                                $groupUnlinkError++
                                if ($verboseLogging -eq $true) {
                                    $ex = $PSItem
                                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                                    }
                                    else {
                                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                                    }
                                    Write-Verbose $warningMessage
                                    Write-Verbose $errorMessage
                                }
                            }
                        }
                        
                        if ($groupUnlinkSuccess -gt 0) {
                            $groupsModified = $true
                        }
                    }
                    
                    # Add groups
                    if (($changes.ToAdd | Measure-Object).Count -gt 0) {
                        $groupLinkSuccess = 0
                        $groupLinkError = 0
                        
                        if ($verboseLogging -eq $true) {
                            Write-Verbose "Adding $(($changes.ToAdd | Measure-Object).Count) group(s) to product [$($existingProduct.name)]"
                        }
                        
                        foreach ($groupToAdd in $changes.ToAdd) {
                            $actionMessage = "linking access group [$($groupToAdd.name)] to product [$($existingProduct.name)]"
                            try {
                                if ($dryRun -eq $false) {
                                    $linkBody = [PSCustomObject]@{
                                        groupGuid = $groupToAdd.id
                                    }
                                    
                                    $linkSplatParams = @{
                                        Uri     = "$($helloIDPortalBaseUrl)/api/v1/selfserviceproducts/$($basicProductInfo.productId)/groups"
                                        Method  = 'POST'
                                        Headers = $helloIDHeaders
                                        Body    = ($linkBody | ConvertTo-Json -Depth 10)
                                    }
                                    
                                    $null = Invoke-HelloIDRestMethod @linkSplatParams
                                    $groupLinkSuccess++
                                    
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "Successfully linked access group [$($groupToAdd.name)] to product [$($existingProduct.name)]"
                                    }
                                }
                                else {
                                    if ($verboseLogging -eq $true) {
                                        Write-Verbose "DryRun: Would link access group [$($groupToAdd.name)] to product [$($existingProduct.name)]"
                                    }
                                }
                            }
                            catch {
                                $groupLinkError++
                                if ($verboseLogging -eq $true) {
                                    $ex = $PSItem
                                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                                    }
                                    else {
                                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                                    }
                                    Write-Verbose $warningMessage
                                    Write-Verbose $errorMessage
                                }
                            }
                        }
                        
                        if ($groupLinkSuccess -gt 0) {
                            $groupsModified = $true
                        }
                    }
                    
                    # Track access group updates
                    if ($dryRun -eq $false -and $groupsModified) {
                        $productAccessGroupsUpdatedCount++
                        # Count as successful update (even if only access groups changed)
                        if (-not $updateInstruction.HasPropertyChanges -and -not $updateInstruction.HasActionChanges) {
                            $productUpdatesSuccess++
                        }
                    }
                }
            }
            catch {
                $productUpdatesError++
                
                if ($verboseLogging -eq $true) {
                    $ex = $PSItem
                    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
                        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
                        $errorObj = Resolve-HelloIDError -ErrorObject $ex
                        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
                        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
                    }
                    else {
                        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
                        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
                    }
                    Write-Verbose $warningMessage
                    Write-Verbose $errorMessage
                }
                
                # Skip this product and continue with next
                continue
            }
        }
    }
    if ($dryRun -eq $false) {
        if ($updateThresholdExceeded -eq $false -and ($productUpdatesSuccess -ge 1 -or $productUpdatesError -ge 1 -or $productUpdatesSkipped -ge 1)) {
            Write-StatusMessage -Event Information -Message "Updated HelloID Self service Products. Success: $($productUpdatesSuccess). Skipped: $($productUpdatesSkipped). Error: $($productUpdatesError)"
            Write-SummaryMessage -Event Information -Message "Updated HelloID Self service Products. Success: $($productUpdatesSuccess). Skipped: $($productUpdatesSkipped). Error: $($productUpdatesError)"
            
            # Show detailed breakdown of what was updated
            if ($productPropertiesUpdatedCount -gt 0) {
                Write-StatusMessage -Event Information -Message "  - Products with property updates: $($productPropertiesUpdatedCount)"
                Write-SummaryMessage -Event Information -Message "Products with property updates: $($productPropertiesUpdatedCount)"
            }
            if ($productActionsUpdatedCount -gt 0) {
                Write-StatusMessage -Event Information -Message "  - Products with action updates: $($productActionsUpdatedCount)"
                Write-SummaryMessage -Event Information -Message "Products with action updates: $($productActionsUpdatedCount)"
            }
            if ($productAccessGroupsUpdatedCount -gt 0) {
                Write-StatusMessage -Event Information -Message "  - Products with access group updates: $($productAccessGroupsUpdatedCount)"
                Write-SummaryMessage -Event Information -Message "Products with access group updates: $($productAccessGroupsUpdatedCount)"
            }
        }
        else {
            # No updates were performed - check if this is because update settings are disabled
            if ($overwriteExistingProduct -eq $false -and $overwriteExistingProductAction -eq $false -and $addMissingProductAction -eq $false -and $removeUnconfiguredActions -eq $false -and $accessGroupUpdateBehavior -eq "None") {
                # All update settings are disabled
                Write-StatusMessage -Event Information -Message "Skipped [$(($existingProducts | Measure-Object).Count)] existing HelloID Self service Products (all update settings are disabled)"
                Write-SummaryMessage -Event Information -Message "Skipped [$(($existingProducts | Measure-Object).Count)] existing HelloID Self service Products (all update settings are disabled)"
            }
        }
        
        # Show resource owner group rename results
        if ($updateResourceOwnerGroupOnNameChange -eq $true -and $resourceOwnerMode -eq "Calculated") {
            if ($resourceOwnerGroupRenamesSuccess -ge 1 -or $resourceOwnerGroupRenamesError -ge 1) {
                Write-StatusMessage -Event Information -Message "Renamed Resource Owner Groups. Success: $($resourceOwnerGroupRenamesSuccess). Error: $($resourceOwnerGroupRenamesError)"
                Write-SummaryMessage -Event Information -Message "Renamed Resource Owner Groups. Success: $($resourceOwnerGroupRenamesSuccess). Error: $($resourceOwnerGroupRenamesError)"
            }
        }
    }
    else {
        if ($updateThresholdExceeded -eq $false) {
            Write-StatusMessage -Event Warning -Message "DryRun: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] HelloID Self service Products"
            Write-SummaryMessage -Event Warning -Message "DryRun: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] HelloID Self service Products"
        }
    }

    # Summary logging - show success/dry-run message first
    if ($dryRun -eq $false) {
        if (-not $createThresholdExceeded -and -not $obsoleteProductThresholdExceeded -and -not $updateThresholdExceeded) {
            # Calculate actual processed products (creates + updates + removes/disables)
            $actualProductsProcessed = ($productCreatesSuccess + $productCreatesError) + 
            ($productUpdatesSuccess + $productUpdatesError + $productUpdatesSkipped) + 
            ($productRemovesSuccess + $productRemoveserror) + 
            ($productDisablesSuccess + $productDisablesError + $productDisablesSkipped)
            
            # Build summary message based on test run status
            if ($testRun -eq $true) {
                $testRunSuffix = " (Test run: limited operations)"
                Write-StatusMessage -Event Success -Message "Successfully processed [$actualProductsProcessed] HelloID Self service Products from [$(($sourceObjectsInScope | Measure-Object).Count)] source objects$testRunSuffix"
                Write-SummaryMessage -Event Success -Message "Successfully processed [$actualProductsProcessed] HelloID Self service Products from [$(($sourceObjectsInScope | Measure-Object).Count)] source objects$testRunSuffix"
            }
            else {
                Write-StatusMessage -Event Success -Message "Successfully synchronized [$(($sourceObjectsInScope | Measure-Object).Count)] source objects to [$totalProducts] HelloID Self service Products"
                Write-SummaryMessage -Event Success -Message "Successfully synchronized [$(($sourceObjectsInScope | Measure-Object).Count)] source objects to [$totalProducts] HelloID Self service Products"
            }
        }
    }
    else {
        Write-StatusMessage -Event Success -Message "DryRun: Would synchronize [$(($sourceObjectsInScope | Measure-Object).Count)] source objects to [$totalProducts] HelloID Self service Products"
        Write-SummaryMessage -Event Success -Message "DryRun: Would synchronize [$(($sourceObjectsInScope | Measure-Object).Count)] source objects to [$totalProducts] HelloID Self service Products"
    }

    # Check if any thresholds were exceeded and show combined summary
    $anyThresholdExceeded = $createThresholdExceeded -or $obsoleteProductThresholdExceeded -or $updateThresholdExceeded
    
    if ($anyThresholdExceeded) {
        Write-StatusMessage -Event "Error" -Message "One or more thresholds exceeded:"
        
        if ($createThresholdExceeded) {
            Write-StatusMessage -Event "Error" -Message "  - Create threshold exceeded: Would create [$(($newProducts | Measure-Object).Count)] products, but threshold is set to [$createThreshold]"
            if ($dryRun -eq $false) {
                Write-SummaryMessage -Event "Failed" -Message "Create threshold exceeded: Would create [$(($newProducts | Measure-Object).Count)] products, but threshold is set to [$createThreshold]. Increase threshold or investigate why so many products would be created."
            }
            else {
                Write-SummaryMessage -Event "Warning" -Message "DryRun: Create threshold would be exceeded: Would create [$(($newProducts | Measure-Object).Count)] products, but threshold is set to [$createThreshold]"
            }
        }
        
        if ($obsoleteProductThresholdExceeded -and $removeProductBehavior -ne "None") {
            Write-StatusMessage -Event "Error" -Message "  - Remove threshold exceeded: Would $($removeProductBehavior) [$(($obsoleteProducts | Measure-Object).Count)] products, but threshold is set to [$removeThreshold]"
            if ($dryRun -eq $false) {
                Write-SummaryMessage -Event "Failed" -Message "Remove threshold exceeded: Would $($removeProductBehavior) [$(($obsoleteProducts | Measure-Object).Count)] products, but threshold is set to [$removeThreshold]. Increase threshold or investigate why so many products are obsolete."
            }
            else {
                Write-SummaryMessage -Event "Warning" -Message "DryRun: Remove threshold would be exceeded: Would $($removeProductBehavior) [$(($obsoleteProducts | Measure-Object).Count)] products, but threshold is set to [$removeThreshold]"
            }
        }
        
        if ($updateThresholdExceeded) {
            Write-StatusMessage -Event "Error" -Message "  - Update threshold exceeded: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] products (with actual changes), but threshold is set to [$updateThreshold]"
            if ($dryRun -eq $false) {
                Write-SummaryMessage -Event "Failed" -Message "Update threshold exceeded: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] products (with actual changes), but threshold is set to [$updateThreshold]. Increase threshold or investigate why so many products would be updated."
            }
            else {
                Write-SummaryMessage -Event "Warning" -Message "DryRun: Update threshold would be exceeded: Would update [$(($productsNeedingUpdate | Measure-Object).Count)] products (with actual changes), but threshold is set to [$updateThreshold]"
            }
        }
        
        # Exit only after all summary logging is complete (only for non-dry-run)
        exit
    }
}
catch {
    # Calculate actual processed products for error message
    $actualProductsProcessed = ($productCreatesSuccess + $productCreatesError) + 
    ($productUpdatesSuccess + $productUpdatesError + $productUpdatesSkipped) + 
    ($productRemovesSuccess + $productRemoveserror) + 
    ($productDisablesSuccess + $productDisablesError + $productDisablesSkipped)
    Write-SummaryMessage -Event "Failed" -Message "Error during synchronization. Processed [$actualProductsProcessed] products before error occurred"

    $ex = $PSItem
    if ($($ex.Exception.GetType().FullName -eq "Microsoft.PowerShell.Commands.HttpResponseException") -or
        $($ex.Exception.GetType().FullName -eq "System.Net.WebException")) {
        $errorObj = Resolve-HelloIDError -ErrorObject $ex
        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
    }
    else {
        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }
    Write-StatusMessage -Event "Error" -Message $warningMessage
    Write-SummaryMessage -Event "Failed" -Message $errorMessage
    exit
}
