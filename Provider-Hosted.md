# SharePoint Hosted

We'll start this lab by opening the [starting template](https://github.com/CiprianoFreitas/SharePointAddInsWorkShop/tree/master/StartingTemplates/SharePointProviderHosted) which contains a barebones project that will allow us to quickly get to the important stuff.

## Create a SharePoint list
SharePoint uses lists as a way to persist data, we'll start by creating a folder in the sharepoint project **(not the `web` project!)** which we'll name **Lists**, inside this folder we'll create a list by **right clicking** the folder selecting **Add -> New Item** and the selecting **List** inside the **Office/SharePoint** category. Lets name it `Teams`

![creating a list](http://i.imgur.com/bLEj512.png)

Accept the default options in the create dialog window. The next step is creating the different fields that the list will store.

Double click the newly created list and you'll see a grid containing a field `Title`.
Add the fields that appear in the following image

![Create fields](http://i.imgur.com/upIOILb.png)


## Write data in a SharePoint list
Now we want to store some information in the list we just created, in this exercise we'll use the CSOM library available in SharePoint that can be easily used by .NET code.

In the starting template we've already have the skeleton of the code that we need to complete.

Open the `HomeController` in the **Controllers** folder.

The first step is the get the SharePoint context that allows SharePoint to get its permission tokens.

`var spContext = SharePointContextProvider.Current.GetSharePointContext(HttpContext);`

Add the previous line where indicated by the comment in the `Index` function of the `HomeController` file.

Then we create a disposable client context that is used to perform queries to SharePoint.

            using (var clientContext = spContext.CreateUserClientContextForSPAppWeb())
            {
               
            }
       
Now we can use the context to create list items, add the following code inside de brackets of the disposable context to save the information to the list

                List teamsList = clientContext.Web.Lists.GetByTitle("Teams");

                var itemCreateInfo = new ListItemCreationInformation();

                ListItem newTeam = null;

                //Here we store the results in a sharepoint List
                foreach (var team in resultsFromApi)
                {
                    newTeam = teamsList.AddItem(itemCreateInfo);
                    newTeam["Title"] = team.Name;
                    newTeam["Position"] = team.Position;
                    newTeam["Points"] = team.Points;
                    newTeam["Played"] = team.Played;

                    newTeam.Update();

                }
                clientContext.ExecuteQuery();

Everytime we open the app we save the information that we fetched from an external service, the next step is reading that information from the list.

## Reading data from a SharePoint list

For demonstration purposes we'll read the saved information right after we save it. You can add the following code right after the code we used to save the information

                List list = clientContext.Web.Lists.GetByTitle("Teams");

                ListItemCollection listItems = list.GetItems(CamlQuery.CreateAllItemsQuery());

                clientContext.Load(listItems);
                clientContext.ExecuteQuery();

                var resultsFromSharepoint = listItems.Select(x => new Team()
                {
                    Name = x["Title"] + string.Empty,
                    Points = Convert.ToInt32(x["Points"]),
                    Played = Convert.ToInt32(x["Played"]),
                    Position = Convert.ToInt32(x["Position"])
                });


                var model = new Results()
                {
                    ResultsFromAPI = resultsFromApi,
                    ResultsFromSharePoint = resultsFromSharepoint
                };

                return View(model);

Now everytime we open the app we fetch the premier league scoreboard from an external API and show it in the app. 

**That's it!** You've just created a simple SharePoint app