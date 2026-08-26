using System;
using System.Collections.Generic;
using FirebirdSql.Data.FirebirdClient;
using Program3;
using System.Linq;
using System.IO;
using System.Diagnostics;
using System.Text.Json;
using Newtonsoft.Json;
using Spire.Doc;


public class Program
{
    static string connectionString =
                "User = SYSDBA;" +
                "Password = masterkey;" +
                "Database = Z:\\Data_Base\\BASA.FDB;" +
                "DataSource = localhost;" +
                "Port = 3050;" +
                "Dialect = 3;";
    static List<InfoTasks> tasks = new List<InfoTasks>();
    static string sqlAdd = "INSERT INTO TASKS (TITLE, TERM, ID, SCORE, COST, PRIORITAT) VALUES (@title, @term, @id, @score, @cost, @priority)";
    static string sqlDownload = "SELECT TITLE, TERM, ID, SCORE, COST, PRIORITAT FROM TASKS";
    static string sqlDelete = "DELETE FROM TASKS WHERE ID = @id";
    static string sqlUpdate = "UPDATE TASKS SET TITLE = @title, TERM = @term, SCORE = @score, COST = @cost, PRIORITAT = @priority WHERE ID = @id";
    static string sqlFind = "SELECT TITLE, TERM, ID, SCORE, COST, PRIORITAT FROM TASKS WHERE ID = @id";

    static void Main()
    {
        DOWNLOAD_RESULT();

        while (true)
        {
            Console.WriteLine("Welcome to your To-Do List!");
            Console.WriteLine("Please choose an option:");
            Console.WriteLine("Write 1 to View tasks");
            Console.WriteLine("Write 2 to Add a task");
            Console.WriteLine("Write 3 to Update a task");
            Console.WriteLine("Write 4 to Delete a task");
            Console.WriteLine("Write 5 to Search tasks (database)");
            Console.WriteLine("Write 6 to Find a task in the downloaded list");
            Console.WriteLine("Write 7 to Show tasks sorted from high to low");
            Console.WriteLine("Write 8 to Show tasks sorted from low to high");
            Console.WriteLine("Write 9 to Export tasks to TXT");
            Console.WriteLine("Write 10 to Import tasks from TXT");
            Console.WriteLine("Write 11 to Save tasks as JSON");
            Console.WriteLine("Write 12 to Save tasks to Word");
            Console.WriteLine("Write 15 to Exit");

            Console.WriteLine("Choose an option:");
            string input1 = Console.ReadLine();
            switch (input1)
            {
                case "1":
                    Console.WriteLine("View tasks");
                    VIEW_RESULT();
                    break;
                case "2":
                    Console.WriteLine("Add a task");
                    Add_RESULT();
                    break;
                case "3":
                    Console.WriteLine("Update a task");
                    Update_RESULT();
                    break;
                case "4":
                    Console.WriteLine("Delete a task");
                    Delete_RESULT();
                    break;

                case "5":
                    Console.WriteLine("Search tasks (database)");
                    SearchMachine();
                    break;
                case "6":
                    Console.WriteLine("Find a task in the downloaded list");
                    FIND_SM_TASKS_IN_LIST();
                    break;
                case "7":
                    Console.WriteLine("Show tasks sorted from high to low");
                    SHOW_WITH_SORT_FROM_HIGH_TO_LOW();
                    break;
                case "8":
                    Console.WriteLine("Show tasks sorted from low to high");
                    SHOW_WITH_SORT_FROM_LOW_TO_HIGH();
                    break;
                case "9":
                    Console.WriteLine("Export tasks to TXT");
                    ExportTasksInTXT();
                    break;
                case "10":
                    Console.WriteLine("Import tasks from TXT");
                    ImportTasksFromTXT();
                    break;
                case "11":
                    Console.WriteLine("Save tasks as JSON");
                    SaveTasksAsJSON();
                    break;
                case "12":
                    Console.WriteLine("Save tasks to Word");
                    SaveToWord();
                    break;
                case "15":
                    Console.WriteLine("Exit");
                    Exit();
                    return;
                default:
                    Console.WriteLine("Invalid input. Please try again.");
                    break;
            }
        }
    }
    static void Update_RESULT()
    {
        try
        {
            FbConnection connectionUpdate = new FbConnection(connectionString);
            connectionUpdate.Open();
            Console.WriteLine("Preparing to update a task");
            Console.ReadKey();
            Console.WriteLine("Enter your ID and Title for confirmation");
            string inuptCheckId = Console.ReadLine();
            string inuptCheckTitle = Console.ReadLine();
            Console.WriteLine("Enter the ID of the task you want to update");
            string inputUpdateId = Console.ReadLine();
            Console.WriteLine("Enter new Title, Term, Score, Cost and Priority");
            string inputTitle = Console.ReadLine();
            string inputTerm = Console.ReadLine();
            string inputScore = Console.ReadLine();
            string inputCost = Console.ReadLine();
            string inputPriority = Console.ReadLine();
            using (FbCommand command = new FbCommand(sqlUpdate, connectionUpdate))
            {
                command.Parameters.AddWithValue("@title", inputTitle);
                command.Parameters.AddWithValue("@term", inputTerm);
                command.Parameters.AddWithValue("@score", inputScore);
                command.Parameters.AddWithValue("@cost", inputCost);
                command.Parameters.AddWithValue("@priority", inputPriority);
                command.Parameters.AddWithValue("@id", inputUpdateId);
                int rowsAffected = command.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    Console.WriteLine("Task updated successfully.");
                }
                else
                {
                    Console.WriteLine("No task found with the specified ID.");
                }
            }
            connectionUpdate.Close();
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
    static void SaveToWord()
    {
        DOWNLOAD_RESULT();
        Document document = new Document();
        Section section = document.AddSection();
        string imagePath = "C:\\Users\\friji\\Downloads\\image.jpg";
        if (File.Exists(imagePath))
        {
            section.AddParagraph().AppendPicture(imagePath);
        }
        else
        {
            section.AddParagraph().AppendText($"EROR: File '{imagePath}' not found.");
        }
        section.AddParagraph().AppendText("List Task:");
        foreach (InfoTasks task in tasks)
        {
            section.AddParagraph().AppendText($"Title: {task.title}");
            section.AddParagraph().AppendText($"Term: {task.term}");
            section.AddParagraph().AppendText($"ID: {task.id}");
            section.AddParagraph().AppendText($"Score: {task.score}");
            section.AddParagraph().AppendText($"Cost: {task.cost}");
            section.AddParagraph().AppendText($"Priority: {task.priority}");
            section.AddParagraph().AppendText("------------------------------------------------");
        }
        document.SaveToFile("tasksDenis.docx", FileFormat.Docx);
        Console.WriteLine("Tasks saved to tasksDenis.docx");
    }
    static void ExportTasksInTXT()
    {
        DOWNLOAD_RESULT();
        Console.WriteLine("Enter a note to include with the export (optional):");
        string note = Console.ReadLine();
        Console.WriteLine("Writing tasks to tasks.txt...");
        foreach (InfoTasks task in tasks)
        {
            File.AppendAllText("tasks.txt", "Title: " + task.title + "\n");
            File.AppendAllText("tasks.txt", "Term: " + task.term + "\n");
            File.AppendAllText("tasks.txt", "ID: " + task.id + "\n");
            File.AppendAllText("tasks.txt", "Score: " + task.score + "\n");
            File.AppendAllText("tasks.txt", "Cost: " + task.cost + "\n");
            File.AppendAllText("tasks.txt", "Priority: " + task.priority + "\n");
            File.AppendAllText("tasks.txt", "\n" + "------------------------------------------------" + "\n");
        }
        Console.WriteLine("Tasks exported to tasks.txt");
    }
    static void ImportTasksFromTXT()
    {
        Console.WriteLine("Task list from tasks.txt:");
        Stopwatch sw = new Stopwatch();
        sw.Start();
        if (File.Exists("tasks.txt"))
        {
            string text = File.ReadAllText("tasks.txt");
            sw.Stop();
            Console.WriteLine(text);
        }
        else
        {
            sw.Stop();
            Console.WriteLine("File tasks.txt not found.");
        }
        Console.WriteLine("Elapsed time: " + sw.ElapsedMilliseconds + " ms");
    }

    static void SHOW_WITH_SORT_FROM_HIGH_TO_LOW()
    {
        DOWNLOAD_RESULT();
        Console.WriteLine("Choose the field to sort by: title, term, id, score, cost, priority");
        string field = (Console.ReadLine() ?? string.Empty).Trim().ToLowerInvariant();  // input validation and normalization

        // create a local projection where .score contains the chosen field so the existing sorting code can work
        var original = Program.tasks; // explicit access to the static field
        var projected = original.Select(t => new InfoTasks
        {
            title = t.title,
            term = t.term,
            id = t.id,
            // place the chosen field into the 'score' property for sorting
            score = field == "title" ? t.title :
                    field == "term" ? t.term :
                    field == "id" ? t.id :
                    field == "cost" ? t.cost :
                    field == "priority" ? t.priority :
                    t.score,
            cost = t.cost,
            priority = t.priority
        }).ToList();

        IEnumerable<string> query = from task in projected
                                    orderby task.score descending
                                    select task.score;
        foreach (string sort in query)
        {
            Console.WriteLine(sort);
        }
    }
    static void SaveTasksAsJSON()
    {
        DOWNLOAD_RESULT();
        string json = JsonConvert.SerializeObject(tasks);
        Console.WriteLine("Saving tasks as JSON:");
        Console.WriteLine(json);
        string filePath = "tasks.json";
        File.WriteAllText(filePath, json);
        Console.WriteLine($"Tasks saved to {filePath}");
    }
    static void SHOW_WITH_SORT_FROM_LOW_TO_HIGH() // similar to SHOW_WITH_SORT_FROM_HIGH_TO_LOW but ascending
    {
        DOWNLOAD_RESULT();
        Console.WriteLine("Choose the field to sort by: title, term, id, score, cost, priority");
        string field = (Console.ReadLine() ?? string.Empty).Trim().ToLowerInvariant();

        var original = Program.tasks;
        var projected = original.Select(t => new InfoTasks
        {
            title = t.title,
            term = t.term,
            id = t.id,
            score = field == "title" ? t.title :
                    field == "term" ? t.term :
                    field == "id" ? t.id :
                    field == "cost" ? t.cost :
                    field == "priority" ? t.priority :
                    t.score,
            cost = t.cost,
            priority = t.priority
        }).ToList();

        IEnumerable<string> query = from task in projected
                                    orderby task.score
                                    select task.score;

        foreach (string sort in query)
        {
            Console.WriteLine(sort);
        }
    }


    static void DOWNLOAD_RESULT()
    {
        tasks.Clear();
        using (var connectionView = new FbConnection(connectionString))
        {
            connectionView.Open();
            using (var cmd = new FbCommand(sqlDownload, connectionView))
            {
                using (var reader = cmd.ExecuteReader())
                {

                    while (reader.Read())
                    {
                        string title = reader["TITLE"].ToString();
                        string term = reader["TERM"].ToString();
                        string id = reader["ID"].ToString();
                        string score = reader["SCORE"].ToString();
                        string cost = reader["COST"].ToString();
                        string priority = reader["PRIORITAT"].ToString();
                        InfoTasks thistask = new InfoTasks();
                        thistask.title = title;
                        thistask.term = term;
                        thistask.id = id;
                        thistask.score = score;
                        thistask.cost = cost;
                        thistask.priority = priority;
                        tasks.Add(thistask);
                    }
                }
            }
        }
        Console.WriteLine("Data loaded from the database");
    }

    static void VIEW_RESULT()
    {
        DOWNLOAD_RESULT();
        try
        {
            Console.WriteLine("Displaying your tasks");
            if (tasks.Count == 0)
            {
                Console.WriteLine("You have no tasks");
                return;
            }
            foreach (InfoTasks task in tasks)
            {
                Console.WriteLine("Title: " + task.title);
                Console.WriteLine("Term: " + task.term);
                Console.WriteLine("ID: " + task.id);
                Console.WriteLine("Score: " + task.score);
                Console.WriteLine("Cost: " + task.cost);
                Console.WriteLine("Priority: " + task.priority);
                Console.WriteLine("------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
    static void FIND_SM_TASKS_IN_LIST()
    {
        DOWNLOAD_RESULT();
        Console.WriteLine("Enter the ID of the task you want to find:");
        string id = Console.ReadLine();

        try
        {
            Console.WriteLine("Searching the downloaded list");
            if (tasks.Count == 0)
            {
                Console.WriteLine("You have no tasks");
                return;
            }
            foreach (InfoTasks task in tasks)
            {
                if (task.id == id)
                {
                    Console.WriteLine("Title: " + task.title);
                    Console.WriteLine("Term: " + task.term);
                    Console.WriteLine("ID: " + task.id);
                    Console.WriteLine("Score: " + task.score);
                    Console.WriteLine("Cost: " + task.cost);
                    Console.WriteLine("Priority: " + task.priority);
                    Console.WriteLine("------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------");

                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    static void Add_RESULT()
    {
        FbConnection connectionAdd = new FbConnection(connectionString);
        connectionAdd.Open();
        Console.WriteLine("Preparing to add a task");
        Console.ReadKey();
        Console.WriteLine("Enter Title, Term, ID, Score, Cost and Priority");
        string inputTitle = Console.ReadLine();
        string inputTerm = Console.ReadLine();
        string inputId = Console.ReadLine();
        string inputScore = Console.ReadLine();
        string inputCost = Console.ReadLine();
        string inputPriority = Console.ReadLine();
        using (FbCommand command = new FbCommand(sqlAdd, connectionAdd))
        {
            command.Parameters.AddWithValue("@title", inputTitle);
            command.Parameters.AddWithValue("@term", inputTerm);
            command.Parameters.AddWithValue("@id", inputId);
            command.Parameters.AddWithValue("@score", inputScore);
            command.Parameters.AddWithValue("@cost", inputCost);
            command.Parameters.AddWithValue("@priority", inputPriority);
            command.ExecuteNonQuery();
        }
        connectionAdd.Close();
    }
    static void Delete_RESULT()
    {
        try
        {
            FbConnection connectionDelete = new FbConnection(connectionString);
            connectionDelete.Open();
            Console.WriteLine("Preparing to delete a task");
            Console.ReadKey();
            Console.WriteLine("Enter your ID and Title for confirmation");
            string inuptCheckId = Console.ReadLine();
            string inuptCheckTitle = Console.ReadLine();

            Console.WriteLine("Enter the ID to delete (all tasks with this ID will be removed)");
            string inputDeleteId = Console.ReadLine();
            using (FbCommand command = new FbCommand(sqlDelete, connectionDelete))
            {
                command.Parameters.AddWithValue("@id", inputDeleteId);
                command.ExecuteNonQuery();
            }
            connectionDelete.Close();
            Console.WriteLine("Delete completed");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    static void Exit()
    {
        Console.WriteLine("Exit");
        Console.ReadKey();
    }
    static void SearchMachine()
    {
        Console.WriteLine("Search tasks (choose one of: ID, Title, Term, Score, Priority, Cost)");
        string inputSm = Console.ReadLine();
        string inputId1;
        string inputTitle1;
        string inputTerm1;
        string inputScore1;
        string inputCost1;
        string inputPriority1;
        string SQL = string.Empty;
        if (inputSm == "ID")
        {
            Console.WriteLine("You chose search by ID");
            Console.WriteLine("Enter id:");
            inputId1 = Console.ReadLine();
        }
        else if (inputSm == "Title")
        {
            Console.WriteLine("You chose search by Title");
            Console.WriteLine("Enter Title:");
            inputTitle1 = Console.ReadLine();
        }
        else if (inputSm == "Term")
        {
            Console.WriteLine("You chose search by Term");
            Console.WriteLine("Enter Term:");
            inputTerm1 = Console.ReadLine();
        }
        else if (inputSm == "Score")
        {
            Console.WriteLine("You chose search by Score");
            Console.WriteLine("Enter Score:");
            inputScore1 = Console.ReadLine();
        }
        else if (inputSm == "Cost")
        {
            Console.WriteLine("You chose search by Cost");
            Console.WriteLine("Enter Cost:");
            inputCost1 = Console.ReadLine();
        }
        else if (inputSm == "Priority")
        {
            Console.WriteLine("You chose search by Priority");
            Console.WriteLine("Enter Priority:");
            inputPriority1 = Console.ReadLine();
        }
        else
        {
            Console.WriteLine("Unknown search field.");
            return;
        }
        Console.WriteLine("Enter value to search for:");
        string inputId = Console.ReadLine();
        using (var connectionSearch = new FbConnection(connectionString))
        {
            connectionSearch.Open();


            string column;
            string value;
            switch ((inputSm ?? string.Empty).Trim().ToLowerInvariant())
            {
                case "id":
                    column = "ID";
                    Console.WriteLine("Enter id:");
                    value = Console.ReadLine();
                    break;
                case "title":
                    column = "TITLE";
                    Console.WriteLine("Enter Title:");
                    value = Console.ReadLine();
                    break;
                case "term":
                    column = "TERM";
                    Console.WriteLine("Enter Term:");
                    value = Console.ReadLine();
                    break;
                case "score":
                    column = "SCORE";
                    Console.WriteLine("Enter Score:");
                    value = Console.ReadLine();
                    break;
                case "cost":
                    column = "COST";
                    Console.WriteLine("Enter Cost:");
                    value = Console.ReadLine();
                    break;
                case "priority":
                    column = "PRIORITAT";
                    Console.WriteLine("Enter Priority:");
                    value = Console.ReadLine();
                    break;
                default:
                    Console.WriteLine("Unknown search field.");
                    return;
            }

            string query = $"SELECT TITLE, TERM, ID, SCORE, COST, PRIORITAT FROM TASKS WHERE {column} = @value";
            using (var cmd = new FbCommand(query, connectionSearch))
            {
                cmd.Parameters.AddWithValue("@value", value);
                using (var reader = cmd.ExecuteReader())
                {
                    if (!reader.HasRows)
                    {
                        Console.WriteLine($"{inputSm} not found");
                    }
                    else
                    {
                        while (reader.Read())
                        {
                            Console.WriteLine("Title: " + reader["TITLE"].ToString());
                            Console.WriteLine("Term: " + reader["TERM"].ToString());
                            Console.WriteLine("ID: " + reader["ID"].ToString());
                            Console.WriteLine("Score: " + reader["SCORE"].ToString());
                            Console.WriteLine("Cost: " + reader["COST"].ToString());
                            Console.WriteLine("Priority: " + reader["PRIORITAT"].ToString());
                            Console.WriteLine("------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------");
                        }
                    }
                }
            }
        }
    }
}
