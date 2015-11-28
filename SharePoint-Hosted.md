# SharePoint Hosted

We'll start this lab by creating a new Office/Sharepoint Add-In [Create Project](https://msdn.microsoft.com/en-us/library/office/fp142379.aspx#Create).
This contains a barebones project that will allow us to quickly get to the important stuff.

## Create a SharePoint list
SharePoint uses lists as a way to persist data, we'll start by creating a folder in the project which we'll name **Lists**, inside this folder we'll create a list by **right clicking** the folder selecting **Add -> New Item** and the selecting **List** inside the **Office/SharePoint** category. Lets name it `Users`

![creating a list](http://i.imgur.com/bLEj512.png)

Accept the default options in the create dialog window. The next step is creating the different fields that the list will store.

Double click the newly created list and you'll see a grid containing a field `Title`. Add a new one with the name `Age`

![add field to list](http://i.imgur.com/PObZEsF.png)

## Write data in a SharePoint list
Now we want to store some information in the list we just created, in this exercise we'll use the REST services available in SharePoint that can be easily accessed via javascript.

In the starting template we've already have the skeleton of the code that we need to complete.

Open the file `App.js` in the **Scripts** folder and locate the `saveUser` function and replace it by the code bellow 


    function saveUser() {
        var newUser = {
            '__metadata': { 'type': 'SP.Data.UsersListItem' },
            'Title': $('#username').val(),
            'Age': $('#age').val()
        };

        addUserToUsersContainer(newUser);
        $.ajax({
            url: appweburl + "/_api/lists/getbytitle('Users')/items",
            type: "POST",
            data: JSON.stringify(newUser),
            headers: {
                "X-RequestDigest": $('#__REQUESTDIGEST').val(),
                "IF-MATCH": "*",
                accept: "application/json;odata=verbose",
                "Content-Type": "application/json;odata=verbose"
            },
            success: function () {
                location.reload()
            }
        });
    }

In the app you can now fill some information in the text inputs add click the add button to save the information in the SharePoint App, the next step is reading that information from the list.

## Reading data from a SharePoint list

To be able to read the saved information when we open the app we need to add something to the `getAllUsers` function. Replace it by the following code

    function getAllUsers() {
        $.ajax({
            url: appweburl + "/_api/lists/getbytitle('Users')/items",
            type: "GET",
            headers: {
                accept: "application/json;odata=verbose",
                "Content-Type": "application/json;odata=verbose"
            },
            success: function (data) {
                var results = data.d.results;
                for (var i = 0; i < results.length; i++) {
                    addUserToUsersContainer(results[i]);
                }
            }
        });
    }

    function addUserToUsersContainer(user) {
        $('<li>' + user.Title + ' - ' + user.Age + ' (<a href="#" onclick="deleteUser(' + user.Id + ')">Delete User</a>)</li>').appendTo($('#results'));
    }


Now everytime we open the app we fetch the saved users from the list and show them in the app. 

Now we only need to learn how to delete them.

## Delete data from a SharePoint list
If we try to click the **Delete** link in the app it doesn't do anything. That's because we need to implement our final function. Replace the `deleteUser` function with the code bellow to be able to delete the users


	function deleteUser(userId) {
	    $.ajax({
	        url: appweburl + "/_api/lists/getbytitle('Users')/items(" + userId + ")",
	        type: "POST",
	        headers: {
	            "X-RequestDigest": $('#__REQUESTDIGEST').val(),
	            "IF-MATCH": "*",
	            "X-HTTP-Method": "DELETE"
	        },
	        success: function(){
	            location.reload();
	        }
	    });
	    return false;
	}

Open your default.aspx and replace these two contentareas:

``` 

<%-- The markup in the following Content element will be placed in the TitleArea of the page --%>
<asp:Content ContentPlaceHolderID="PlaceHolderPageTitleInTitleArea" runat="server">
    SharePoint Add-ins Demo
</asp:Content>

<%-- The markup and script in the following Content element will be placed in the <body> of the page --%>
<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">

    <div>
        <input id="username" placeholder="User Name" type="text" value="" />
        <input id="age" placeholder="Age" type="number" value="" />
        <button type="button" id="addBtn">Add</button>
    </div>
    <hr />
    <div>
        <ul id="results">

        </ul>
    </div>
</asp:Content>
``` 

finally, let's change the entry point for the app:

``` 
    // This code runs when the DOM is ready and creates a context object which is needed to use the SharePoint object model
    $(document).ready(function () {
        getAllUsers();
        $('#addBtn').click(saveUser);
    });


```

Hit F5 and debug! Post your issues [here](https://github.com/CiprianoFreitas/SharePointAddInsWorkShop/issues)
**That's it!** You've just created a simple SharePoint app