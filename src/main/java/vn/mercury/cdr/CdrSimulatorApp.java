package vn.mercury.cdr;

import javafx.application.Application;
import javafx.application.Platform;
import javafx.beans.property.BooleanProperty;
import javafx.beans.property.ObjectProperty;
import javafx.beans.property.SimpleBooleanProperty;
import javafx.beans.property.SimpleObjectProperty;
import javafx.beans.property.SimpleStringProperty;
import javafx.beans.property.StringProperty;
import javafx.collections.FXCollections;
import javafx.collections.ObservableList;
import javafx.concurrent.Task;
import javafx.geometry.Insets;
import javafx.geometry.Pos;
import javafx.scene.Node;
import javafx.scene.Scene;
import javafx.scene.control.*;
import javafx.scene.control.cell.CheckBoxTableCell;
import javafx.scene.input.KeyCode;
import javafx.scene.input.KeyEvent;
import javafx.scene.layout.*;
import javafx.stage.FileChooser;
import javafx.stage.Stage;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.sql.SQLException;
import java.time.Instant;
import java.time.ZoneOffset;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.Predicate;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** Desktop tool for sending the CDR cURLs stored in an Excel file. */
public final class CdrSimulatorApp extends Application {
    private static final DateTimeFormatter ISO_MILLIS = DateTimeFormatter
            .ofPattern("yyyy-MM-dd'T'HH:mm:ss.SSS'Z'")
            .withZone(ZoneOffset.UTC);
    private static final Pattern ENDPOINT = Pattern.compile("/charge/offline/(data|session|event)(?=['\\\"\\s\\\\]|$)", Pattern.CASE_INSENSITIVE);
    private static final Pattern CUSTOMER_SUBSCRIPTION = Pattern.compile("/customers/([^/]+)/subscriptions/([^/]+)/charge/offline/(data|session|event)", Pattern.CASE_INSENSITIVE);
    private static final Pattern ACCESS_KEY = Pattern.compile("(?i)(--header\\s+['\\\"]\\s*accessKey\\s*:\\s*)[^'\\\"]*(['\\\"])");
    private static final Pattern ACCESS_KEY_VALUE = Pattern.compile("(?i)--header\\s+['\\\"]\\s*accessKey\\s*:\\s*([^'\\\"]*)['\\\"]");
    private static final Pattern JSON_STRING = Pattern.compile("(?m)(\\\"%s\\\"\\s*:\\s*\\\")[^\\\"]*(\\\")");
    private static final Pattern RESPONSE_DETAIL_OK = Pattern.compile("\\\"responseDetail\\\"\\s*:\\s*\\\"OK\\\"");
    private static final AtomicInteger SESSION_SEQUENCE = new AtomicInteger();

    private final ObservableList<CdrRow> rows = FXCollections.observableArrayList();
    private final TextField clientId = new TextField();
    private final PasswordField accessKey = new PasswordField();
    private final TextField databaseHost = new TextField();
    private final TextField databasePort = new TextField("5432");
    private final TextField databaseName = new TextField();
    private final TextField databaseSchema = new TextField("aax2");
    private final TextField databaseUser = new TextField();
    private final PasswordField databasePassword = new PasswordField();
    private final CheckBox verifyInDatabase = new CheckBox("Verify results in the database");
    private final ComboBox<SessionIdMode> sessionIdMode = new ComboBox<>(FXCollections.observableArrayList(SessionIdMode.values()));
    private final TextField sessionIdValue = new TextField();
    private final Map<CdrType, IdFields> ids = new EnumMap<>(CdrType.class);
    private final TextArea logArea = new TextArea();
    private final Label fileLabel = new Label("No file selected");
    private final Label resultLabel = new Label("0 CDR");
    private final ObservableList<SubscriptionRow> subscriptions = FXCollections.observableArrayList();
    private final ObservableList<CdrRow> subscriptionResults = FXCollections.observableArrayList();
    private final CheckBox sendToSubscriptions = new CheckBox("Send to the ticked subscriptions");
    private final Label subscriptionFileLabel = new Label("No file selected");
    private final BooleanProperty simulationRunning = new SimpleBooleanProperty(false);
    private volatile boolean stopRequested;
    private final ObjectProperty<ImportedSheet> usageSource = new SimpleObjectProperty<>();
    private final ObjectProperty<ImportedSheet> subscriptionSource = new SimpleObjectProperty<>();
    private TableView<CdrRow> table;
    private Stage stage;

    @Override
    public void start(Stage primaryStage) {
        this.stage = primaryStage;
        primaryStage.setTitle("Mercury CDR Simulator");

        BorderPane root = new BorderPane();
        root.setPadding(new Insets(14));
        root.setTop(buildTopBar());
        root.setCenter(buildCenter());
        root.setBottom(buildLog());
        BorderPane.setMargin(root.getCenter(), new Insets(12, 0, 10, 0));

        Scene scene = new Scene(root, 1320, 820);
        primaryStage.setScene(scene);
        primaryStage.show();
    }

    /** Closing the window also stops sending, instead of finishing the batch in the background. */
    @Override
    public void stop() { stopRequested = true; }

    private Node buildTopBar() {
        Button importButton = new Button("Import Excel");
        importButton.setOnAction(event -> importExcel());
        importButton.disableProperty().bind(simulationRunning);
        Button reloadButton = new Button("Reload");
        reloadButton.setOnAction(event -> reloadUsages());
        reloadButton.disableProperty().bind(simulationRunning.or(usageSource.isNull()));
        Button templateButton = new Button("Create template");
        templateButton.setOnAction(event -> createTemplate());
        Button prepareButton = new Button("Prepare cURL and SQL");
        prepareButton.setOnAction(event -> prepareRows());
        Button simulateButton = new Button("Simulate selected");
        simulateButton.setOnAction(event -> simulateSelected());
        prepareButton.disableProperty().bind(simulationRunning);
        simulateButton.disableProperty().bind(simulationRunning);
        Button stopButton = new Button("Stop");
        stopButton.setOnAction(event -> stopSimulation());
        stopButton.disableProperty().bind(simulationRunning.not());
        Button selectAllButton = new Button("Select all");
        selectAllButton.setOnAction(event -> rows.forEach(row -> row.selected.set(row.hasCurl())));
        Button unselectAllButton = new Button("Unselect all");
        unselectAllButton.setOnAction(event -> rows.forEach(row -> row.selected.set(false)));
        Button exportButton = new Button("Export Excel results");
        exportButton.setOnAction(event -> exportResults());

        HBox buttons = new HBox(8, importButton, reloadButton, templateButton, prepareButton, simulateButton, stopButton, selectAllButton, unselectAllButton, exportButton);
        buttons.setAlignment(Pos.CENTER_LEFT);
        VBox box = new VBox(7,
                new Label("Mercury CDR Simulator"),
                buttons,
                new HBox(12, new Label("File:"), fileLabel, new Region(), resultLabel));
        HBox.setHgrow(box.getChildren().get(2), Priority.ALWAYS);
        return box;
    }

    private Node buildCenter() {
        table = new TableView<>(rows);
        table.setEditable(true);
        table.getColumns().add(selectColumn());
        table.getColumns().add(textColumn("Usage", "usage", 260));
        table.getColumns().add(textColumn("Note", "note", 220));
        table.getColumns().add(textColumn("Data Usage", "dataUsage", 110));
        table.getColumns().add(textColumn("Unit", "unit", 75));
        table.getColumns().add(textColumn("Expected iNew", "expectedInew", 115));
        table.getColumns().add(textColumn("Expected AAX", "expectedAax", 115));
        table.getColumns().add(useToolConfigColumn());
        table.getColumns().add(textColumn("Type", "type", 90));
        table.getColumns().add(textColumn("Session ID", "sessionId", 240));
        table.getColumns().add(textColumn("Status", "status", 160));
        table.getColumns().add(resultColumn());
        table.getColumns().add(textColumn("Database Check", "databaseCheck", 360));
        table.getColumns().add(textColumn("Request", "request", 360));
        table.getColumns().add(textColumn("Response", "response", 360));
        table.setPlaceholder(new Label("Import an Excel file with the Usage and Curl columns."));

        VBox configuration = new VBox(10, buildClientConfiguration(), buildIdConfiguration(), buildSessionIdConfiguration(), buildDatabaseConfiguration(), buildGuide());
        configuration.setPadding(new Insets(0, 0, 0, 12));
        configuration.setPrefWidth(430);
        ScrollPane configurationScroll = new ScrollPane(configuration);
        configurationScroll.setFitToWidth(true);
        configurationScroll.setHbarPolicy(ScrollPane.ScrollBarPolicy.NEVER);
        configurationScroll.setVbarPolicy(ScrollPane.ScrollBarPolicy.AS_NEEDED);
        SplitPane splitPane = new SplitPane(buildTabs(), configurationScroll);
        splitPane.setDividerPositions(0.70);
        return splitPane;
    }

    private TabPane buildTabs() {
        Tab usagesTab = new Tab("Usages", table);
        Tab subscriptionsTab = new Tab("Subscriptions", buildSubscriptions());
        Tab resultsTab = new Tab("Results by subscription", buildSubscriptionResults());
        resultsTab.disableProperty().bind(sendToSubscriptions.selectedProperty().not());
        TabPane tabs = new TabPane(usagesTab, subscriptionsTab, resultsTab);
        tabs.setTabClosingPolicy(TabPane.TabClosingPolicy.UNAVAILABLE);
        return tabs;
    }

    private Node buildSubscriptions() {
        Button importButton = new Button("Import subscriptions");
        importButton.setOnAction(event -> importSubscriptions());
        importButton.disableProperty().bind(simulationRunning);
        Button reloadButton = new Button("Reload");
        reloadButton.setOnAction(event -> reloadSubscriptions());
        reloadButton.disableProperty().bind(simulationRunning.or(subscriptionSource.isNull()));
        Button templateButton = new Button("Create subscription template");
        templateButton.setOnAction(event -> createSubscriptionTemplate());
        Button selectAllButton = new Button("Tick all");
        selectAllButton.setOnAction(event -> subscriptions.forEach(row -> row.selected().set(true)));
        Button unselectAllButton = new Button("Untick all");
        unselectAllButton.setOnAction(event -> subscriptions.forEach(row -> row.selected().set(false)));
        HBox buttons = new HBox(8, importButton, reloadButton, templateButton, selectAllButton, unselectAllButton);

        TableView<SubscriptionRow> subscriptionTable = new TableView<>(subscriptions);
        subscriptionTable.setEditable(true);
        TableColumn<SubscriptionRow, Boolean> selectColumn = new TableColumn<>("Select");
        selectColumn.setCellValueFactory(cell -> cell.getValue().selected());
        selectColumn.setCellFactory(CheckBoxTableCell.forTableColumn(selectColumn));
        selectColumn.setPrefWidth(60);
        TableColumn<SubscriptionRow, String> customerColumn = new TableColumn<>("Customer ID");
        customerColumn.setCellValueFactory(cell -> new SimpleStringProperty(cell.getValue().customerId()));
        customerColumn.setPrefWidth(260);
        TableColumn<SubscriptionRow, String> subscriptionColumn = new TableColumn<>("Subscription ID");
        subscriptionColumn.setCellValueFactory(cell -> new SimpleStringProperty(cell.getValue().subscriptionId()));
        subscriptionColumn.setPrefWidth(260);
        subscriptionTable.getColumns().add(selectColumn);
        subscriptionTable.getColumns().add(customerColumn);
        subscriptionTable.getColumns().add(subscriptionColumn);
        subscriptionTable.setPlaceholder(new Label("Import an Excel file with the Customer ID and Subscription ID columns."));

        VBox box = new VBox(8, buttons, sendToSubscriptions, subscriptionFileLabel, subscriptionTable);
        box.setPadding(new Insets(8));
        VBox.setVgrow(subscriptionTable, Priority.ALWAYS);
        return box;
    }

    private Node buildSubscriptionResults() {
        TableView<CdrRow> resultTable = new TableView<>(subscriptionResults);
        resultTable.getColumns().add(textColumn("Customer ID", "customerId", 140));
        resultTable.getColumns().add(textColumn("Subscription ID", "subscriptionId", 140));
        resultTable.getColumns().add(textColumn("Usage", "usage", 220));
        resultTable.getColumns().add(resultColumn());
        resultTable.getColumns().add(textColumn("Status", "status", 160));
        resultTable.getColumns().add(textColumn("Database Check", "databaseCheck", 360));
        resultTable.getColumns().add(textColumn("Session ID", "sessionId", 240));
        resultTable.getColumns().add(textColumn("Request", "request", 360));
        resultTable.getColumns().add(textColumn("Response", "response", 360));
        resultTable.setFixedCellSize(28); // The Request column is multi-line and would stretch every row.
        resultTable.setPlaceholder(new Label("Results appear here after you prepare or simulate with ticked subscriptions."));
        return resultTable;
    }

    private Node buildClientConfiguration() {
        GridPane grid = new GridPane();
        grid.setHgap(8);
        grid.setVgap(8);
        grid.add(new Label("Client ID"), 0, 0);
        grid.add(clientId, 1, 0);
        grid.add(new Label("Access key"), 0, 1);
        grid.add(accessKey, 1, 1);
        clientId.setPromptText("Blank = any non-1130 client");
        accessKey.setPromptText("Blank = keep cURL value");
        GridPane.setHgrow(clientId, Priority.ALWAYS);
        GridPane.setHgrow(accessKey, Priority.ALWAYS);
        return titled("Test client", grid);
    }

    private Node buildSessionIdConfiguration() {
        sessionIdMode.getSelectionModel().select(SessionIdMode.AUTO);
        sessionIdMode.valueProperty().addListener((observable, previous, current) -> updateSessionIdPrompt());
        updateSessionIdPrompt();
        GridPane grid = new GridPane();
        grid.setHgap(8);
        grid.setVgap(8);
        grid.add(new Label("Mode"), 0, 0);
        grid.add(sessionIdMode, 1, 0);
        grid.add(new Label("Session ID / Prefix"), 0, 1);
        grid.add(sessionIdValue, 1, 1);
        GridPane.setHgrow(sessionIdMode, Priority.ALWAYS);
        GridPane.setHgrow(sessionIdValue, Priority.ALWAYS);
        return titled("Session ID", grid);
    }

    private void updateSessionIdPrompt() {
        SessionIdMode mode = sessionIdMode.getValue();
        sessionIdValue.setDisable(mode == SessionIdMode.AUTO);
        sessionIdValue.setPromptText(switch (mode) {
            case AUTO -> "Generated automatically";
            case EXACT -> "Enter an exact Session ID";
            case PREFIX -> "Enter a prefix";
        });
    }

    private Node buildIdConfiguration() {
        GridPane grid = new GridPane();
        grid.setHgap(8);
        grid.setVgap(8);
        grid.addRow(0, new Label("Type"), new Label("Customer ID"), new Label("Subscription ID"));
        int row = 1;
        for (CdrType type : CdrType.values()) {
            IdFields fields = new IdFields();
            fields.customerId.setPromptText("Blank = keep cURL value");
            fields.subscriptionId.setPromptText("Blank = keep cURL value");
            ids.put(type, fields);
            grid.add(new Label(type.display), 0, row);
            grid.add(fields.customerId, 1, row);
            grid.add(fields.subscriptionId, 2, row);
            GridPane.setHgrow(fields.customerId, Priority.ALWAYS);
            GridPane.setHgrow(fields.subscriptionId, Priority.ALWAYS);
            row++;
        }
        TitledPane pane = titled("IDs by cURL type", grid);
        // These IDs are not used when they come from the subscription file.
        pane.visibleProperty().bind(sendToSubscriptions.selectedProperty().not());
        pane.managedProperty().bind(pane.visibleProperty());
        return pane;
    }

    private Node buildDatabaseConfiguration() {
        databaseHost.setPromptText("e.g. db.example.internal");
        databaseName.setPromptText("Database name");
        databaseUser.setPromptText("Read-only database user");
        databasePassword.setPromptText("Password");
        Button testButton = new Button("Test read-only connection");
        testButton.setOnAction(event -> testDatabaseConnection());

        GridPane grid = new GridPane();
        grid.setHgap(8);
        grid.setVgap(8);
        grid.addRow(0, new Label("Host"), databaseHost);
        grid.addRow(1, new Label("Port"), databasePort);
        grid.addRow(2, new Label("Database"), databaseName);
        grid.addRow(3, new Label("Schema"), databaseSchema);
        grid.addRow(4, new Label("Username"), databaseUser);
        grid.addRow(5, new Label("Password"), databasePassword);
        grid.add(testButton, 1, 6);
        for (Node field : List.of(databaseHost, databasePort, databaseName, databaseSchema, databaseUser, databasePassword)) {
            GridPane.setHgrow(field, Priority.ALWAYS);
        }
        Label notice = new Label("The application executes fixed SELECT queries only. Use a database account with SELECT-only permissions.");
        notice.setWrapText(true);
        TitledPane pane = titled("Database verification (read-only)", new VBox(8, grid, notice));
        pane.setCollapsible(true);
        pane.setExpanded(false);
        for (TextInputControl field : List.of(databaseHost, databasePort, databaseName, databaseSchema, databaseUser, databasePassword)) {
            field.addEventFilter(KeyEvent.KEY_PRESSED, event -> {
                if (event.getCode() == KeyCode.ESCAPE) {
                    pane.setExpanded(false);
                    table.requestFocus();
                    event.consume();
                }
            });
        }
        verifyInDatabase.setSelected(true);
        pane.disableProperty().bind(verifyInDatabase.selectedProperty().not());
        return new VBox(6, verifyInDatabase, pane);
    }

    private Node buildGuide() {
        Label guide = new Label("Input format: the selected worksheet must have 'Usage' and 'Curl' as its first two headers. Optional columns are 'Note', 'Data Usage', 'Unit', 'Expected iNew', and 'Expected AAX'. "
                + "Choose the worksheet to import after selecting the Excel file. "
                + "After editing and saving that file in Excel, click Reload to read it again; your ticks are kept.\n\n"
                + "When preparing cURLs, the tool replaces Customer ID, Subscription ID, accessKey, current UTC timestamps and the selected Session ID value. "
                + "Leave Customer ID, Subscription ID or Access key blank to keep the value already in each cURL. "
                + "Use tool config is selected by default for every Usage; clear it to keep all IDs and Access key from that Usage's original cURL. "
                + "Rows with a Usage but no cURL are marked Missing cURL and cannot be selected. "
                + "Stop ends a running simulation: CDRs that were not sent yet are marked Not sent, and results so far are kept. "
                + "Each Prepare or Simulate action resets the prior run's status, result, request, response, Session ID and SQL checks. "
                + "To send to many subscriptions, import them in the Subscriptions tab and tick the ones you want: every selected Usage is sent once to each of them, and Customer ID and Subscription ID come from that file. "
                + "Session ID can be auto-generated, entered exactly, or auto-generated with a user prefix. "
                + "Verify results in the database is optional. When it is off, no database settings are needed and a CDR with responseDetail OK is marked Sent, not Success. "
                + "When it is on, simulation requires a configured read-only PostgreSQL connection and a successful result requires responseDetail OK, one iNew raw row, exactly two d_cdr rows (the test client and 1130), matching charged_quantity, and matching client 1130 amount. "
                + "Expected iNew maps to c_cdr_inew_raw.charged_quantity; Expected AAX maps to d_cdrs.amount for client 1130. Leave Client ID blank to accept one non-1130 client and client 1130.");
        guide.setWrapText(true);
        return titled("Instructions", guide);
    }

    private Node buildLog() {
        logArea.setEditable(false);
        logArea.setPrefRowCount(5);
        logArea.setWrapText(true);
        TitledPane pane = new TitledPane("Log", logArea);
        pane.setCollapsible(false);
        return pane;
    }

    private TitledPane titled(String title, Node content) {
        TitledPane pane = new TitledPane(title, content);
        pane.setCollapsible(false);
        return pane;
    }

    private TableColumn<CdrRow, Boolean> selectColumn() {
        TableColumn<CdrRow, Boolean> column = new TableColumn<>("Select");
        column.setCellValueFactory(cell -> cell.getValue().selectedProperty());
        column.setCellFactory(ignored -> new CheckBoxTableCell<>() {
            @Override
            public void updateItem(Boolean item, boolean empty) {
                super.updateItem(item, empty);
                setDisable(!empty && getIndex() >= 0 && getIndex() < getTableView().getItems().size()
                        && !getTableView().getItems().get(getIndex()).hasCurl());
            }
        });
        column.setPrefWidth(60);
        return column;
    }

    private TableColumn<CdrRow, Boolean> useToolConfigColumn() {
        TableColumn<CdrRow, Boolean> column = new TableColumn<>("Use tool config");
        column.setCellValueFactory(cell -> cell.getValue().useToolConfigProperty());
        column.setCellFactory(ignored -> new CheckBoxTableCell<>() {
            @Override
            public void updateItem(Boolean item, boolean empty) {
                super.updateItem(item, empty);
                setDisable(!empty && getIndex() >= 0 && getIndex() < getTableView().getItems().size()
                        && !getTableView().getItems().get(getIndex()).hasCurl());
            }
        });
        column.setPrefWidth(125);
        return column;
    }

    private TableColumn<CdrRow, String> textColumn(String title, String property, int width) {
        TableColumn<CdrRow, String> column = new TableColumn<>(title);
        column.setCellValueFactory(cell -> switch (property) {
            case "customerId" -> cell.getValue().customerId;
            case "subscriptionId" -> cell.getValue().subscriptionId;
            case "usage" -> cell.getValue().usageProperty();
            case "note" -> cell.getValue().noteProperty();
            case "dataUsage" -> cell.getValue().dataUsageProperty();
            case "unit" -> cell.getValue().unitProperty();
            case "expectedInew" -> cell.getValue().expectedInewProperty();
            case "expectedAax" -> cell.getValue().expectedAaxProperty();
            case "type" -> cell.getValue().typeProperty();
            case "sessionId" -> cell.getValue().sessionIdProperty();
            case "status" -> cell.getValue().statusProperty();
            case "databaseCheck" -> cell.getValue().databaseCheckProperty();
            case "request" -> cell.getValue().requestProperty();
            default -> cell.getValue().responseProperty();
        });
        column.setPrefWidth(width);
        return column;
    }

    private TableColumn<CdrRow, String> resultColumn() {
        TableColumn<CdrRow, String> column = new TableColumn<>("Result");
        column.setCellValueFactory(cell -> cell.getValue().resultProperty());
        column.setCellFactory(ignored -> new TableCell<>() {
            @Override
            protected void updateItem(String item, boolean empty) {
                super.updateItem(item, empty);
                if (empty || item == null) {
                    setText(null);
                    setStyle("");
                } else {
                    setText(item);
                    setStyle(switch (item) {
                        case "Success" -> "-fx-background-color: #C6EFCE; -fx-text-fill: #006100; -fx-font-weight: bold;";
                        case "Sent" -> "-fx-background-color: #DDEBF7; -fx-text-fill: #1F4E78; -fx-font-weight: bold;";
                        case "Unknown" -> "-fx-background-color: #FFEB9C; -fx-text-fill: #7F6000; -fx-font-weight: bold;";
                        case "Failed" -> "-fx-background-color: #FFC7CE; -fx-text-fill: #9C0006; -fx-font-weight: bold;";
                        default -> "";
                    });
                }
            }
        });
        column.setPrefWidth(110);
        return column;
    }

    private void importExcel() {
        FileChooser chooser = xlsxChooser("Select source Excel file");
        File file = chooser.showOpenDialog(stage);
        if (file == null) return;
        try {
            List<String> sheetNames = readSheetNames(file.toPath());
            String selectedSheet = chooseSheet(sheetNames);
            if (selectedSheet == null) return;

            ImportedSheet source = new ImportedSheet(file.toPath(), selectedSheet);
            rows.setAll(readRows(source.file(), source.sheet()));
            usageSource.set(source);
            fileLabel.setText(source.toString());
            resultLabel.setText(rows.size() + " CDRs imported");
            log("Imported " + rows.size() + " CDRs from " + source);
        } catch (Exception exception) {
            showError("Unable to import Excel", exception.getMessage());
        }
    }

    /** Reads the imported file again. The current rows stay in place when the file cannot be read. */
    private void reloadUsages() {
        ImportedSheet source = usageSource.get();
        try {
            List<CdrRow> reloaded = readRows(source.file(), source.sheet());
            keepUsageChoices(reloaded);
            rows.setAll(reloaded);
            resultLabel.setText(rows.size() + " CDRs reloaded");
            log("Reloaded " + rows.size() + " CDRs from " + source);
        } catch (Exception exception) {
            showReloadError(source, exception);
        }
    }

    /** Keeps the ticks of Usages that are still in the file, matching unchanged rows before edited ones. */
    private void keepUsageChoices(List<CdrRow> reloaded) {
        List<CdrRow> previous = new ArrayList<>(rows);
        List<CdrRow> edited = new ArrayList<>();
        for (CdrRow row : reloaded) {
            if (!keepChoices(row, previous, old -> old.usage.get().equals(row.usage.get())
                    && old.note.get().equals(row.note.get()) && old.originalCurl.equals(row.originalCurl))) edited.add(row);
        }
        for (CdrRow row : edited) keepChoices(row, previous, old -> old.usage.get().equals(row.usage.get()));
    }

    private boolean keepChoices(CdrRow row, List<CdrRow> previous, Predicate<CdrRow> matches) {
        CdrRow match = previous.stream().filter(matches).findFirst().orElse(null);
        if (match == null) return false;
        previous.remove(match);
        if (match.hasCurl() && row.hasCurl()) {
            row.selected.set(match.selected.get());
            row.useToolConfig.set(match.useToolConfig.get());
        }
        return true;
    }

    private void showReloadError(ImportedSheet source, Exception exception) {
        String detail = exception instanceof NoSuchFileException ? "The file no longer exists: " + source.file() : exception.getMessage();
        showError("Unable to reload " + source, detail + "\n\nThe data already in the tool was not changed.");
    }

    private List<String> readSheetNames(Path source) throws IOException {
        try (InputStream input = Files.newInputStream(source); Workbook workbook = WorkbookFactory.create(input)) {
            List<String> sheetNames = new ArrayList<>();
            for (int index = 0; index < workbook.getNumberOfSheets(); index++) {
                sheetNames.add(workbook.getSheetName(index));
            }
            if (sheetNames.isEmpty()) {
                throw new IOException("The selected Excel file does not contain any worksheets.");
            }
            return sheetNames;
        }
    }

    private String chooseSheet(List<String> sheetNames) {
        ChoiceDialog<String> dialog = new ChoiceDialog<>(sheetNames.get(0), sheetNames);
        dialog.setTitle("Select worksheet");
        dialog.setHeaderText("Select the worksheet to import");
        dialog.setContentText("Worksheet:");
        return dialog.showAndWait().orElse(null);
    }

    private List<CdrRow> readRows(Path source, String sheetName) throws IOException {
        try (InputStream input = Files.newInputStream(source); Workbook workbook = WorkbookFactory.create(input)) {
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new IOException("The selected worksheet was not found in the Excel file.");
            }
            return rowsFromTwoColumnSheet(sheet);
        }
    }

    private List<CdrRow> rowsFromTwoColumnSheet(Sheet sheet) throws IOException {
        DataFormatter formatter = new DataFormatter();
        Row header = sheet.getRow(sheet.getFirstRowNum());
        if (header == null || !"usage".equalsIgnoreCase(value(formatter, header.getCell(0)).trim())
                || !"curl".equalsIgnoreCase(value(formatter, header.getCell(1)).trim())) {
            throw new IOException("The selected worksheet must start with the Usage and Curl columns.");
        }
        Map<String, Integer> columns = optionalColumns(formatter, header);
        List<CdrRow> imported = new ArrayList<>();
        for (int index = header.getRowNum() + 1; index <= sheet.getLastRowNum(); index++) {
            Row row = sheet.getRow(index);
            if (row == null) continue;
            String usage = value(formatter, row.getCell(0));
            String curl = value(formatter, row.getCell(1));
            String note = cellAt(formatter, row, columns, "note");
            String dataUsage = cellAt(formatter, row, columns, "data usage");
            String unit = cellAt(formatter, row, columns, "unit");
            String expectedInew = cellAt(formatter, row, columns, "expected inew");
            String expectedAax = cellAt(formatter, row, columns, "expected aax");
            if (!usage.isBlank()) {
                imported.add(new CdrRow(usage, curl, note, dataUsage, unit, expectedInew, expectedAax));
            } else if (!curl.isBlank()) {
                throw new IOException("Row " + (index + 1) + " has a Curl but no Usage.");
            }
        }
        return imported;
    }

    private Map<String, Integer> optionalColumns(DataFormatter formatter, Row header) throws IOException {
        Set<String> allowed = Set.of("note", "data usage", "unit", "expected inew", "expected aax");
        Map<String, Integer> columns = new HashMap<>();
        for (int index = 2; index < header.getLastCellNum(); index++) {
            String name = value(formatter, header.getCell(index)).trim().toLowerCase(Locale.ROOT).replaceAll("\\s+", " ");
            if (name.isBlank()) continue;
            if (!allowed.contains(name)) {
                throw new IOException("Unsupported column '" + value(formatter, header.getCell(index)) + "'. Allowed optional columns: Note, Data Usage, Unit, Expected iNew, Expected AAX.");
            }
            if (columns.putIfAbsent(name, index) != null) {
                throw new IOException("The worksheet contains the optional column '" + name + "' more than once.");
            }
        }
        return columns;
    }

    private String cellAt(DataFormatter formatter, Row row, Map<String, Integer> columns, String columnName) {
        Integer index = columns.get(columnName);
        return index == null ? "" : value(formatter, row.getCell(index));
    }

    private String value(DataFormatter formatter, org.apache.poi.ss.usermodel.Cell cell) {
        return cell == null ? "" : formatter.formatCellValue(cell).trim();
    }

    private void createTemplate() {
        FileChooser chooser = xlsxChooser("Save input template");
        chooser.setInitialFileName("cdr-input-template.xlsx");
        File file = chooser.showSaveDialog(stage);
        if (file == null) return;
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("CDR Input");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("Usage");
            header.createCell(1).setCellValue("Curl");
            header.createCell(2).setCellValue("Note");
            header.createCell(3).setCellValue("Data Usage");
            header.createCell(4).setCellValue("Unit");
            header.createCell(5).setCellValue("Expected iNew");
            header.createCell(6).setCellValue("Expected AAX");
            sheet.setColumnWidth(0, 42 * 256);
            sheet.setColumnWidth(1, 110 * 256);
            sheet.setColumnWidth(2, 42 * 256);
            sheet.setColumnWidth(3, 18 * 256);
            sheet.setColumnWidth(4, 12 * 256);
            sheet.setColumnWidth(5, 18 * 256);
            sheet.setColumnWidth(6, 18 * 256);
            try (OutputStream output = Files.newOutputStream(file.toPath())) { workbook.write(output); }
            log("Created template: " + file.getName());
        } catch (Exception exception) {
            showError("Unable to create template", exception.getMessage());
        }
    }

    private void importSubscriptions() {
        File file = xlsxChooser("Select subscription Excel file").showOpenDialog(stage);
        if (file == null) return;
        try {
            List<String> sheetNames = readSheetNames(file.toPath());
            String selectedSheet = sheetNames.size() == 1 ? sheetNames.get(0) : chooseSheet(sheetNames);
            if (selectedSheet == null) return;
            loadSubscriptions(new ImportedSheet(file.toPath(), selectedSheet), Set.of());
            sendToSubscriptions.setSelected(true);
        } catch (Exception exception) {
            showError("Unable to import subscriptions", exception.getMessage());
        }
    }

    /** Reads the imported file again. The current rows stay in place when the file cannot be read. */
    private void reloadSubscriptions() {
        Set<SubscriptionFile.Subscription> ticked = new HashSet<>();
        for (SubscriptionRow row : subscriptions) {
            if (row.selected().get()) ticked.add(new SubscriptionFile.Subscription(row.customerId(), row.subscriptionId()));
        }
        try {
            loadSubscriptions(subscriptionSource.get(), ticked);
        } catch (Exception exception) {
            showReloadError(subscriptionSource.get(), exception);
        }
    }

    private void loadSubscriptions(ImportedSheet source, Set<SubscriptionFile.Subscription> ticked) throws IOException {
        SubscriptionFile.Content content = SubscriptionFile.read(source.file(), source.sheet());
        subscriptions.setAll(content.subscriptions().stream()
                .map(item -> new SubscriptionRow(new SimpleBooleanProperty(ticked.contains(item)), item.customerId(), item.subscriptionId()))
                .toList());
        subscriptionSource.set(source);
        String summary = subscriptions.size() + " subscriptions"
                + (content.duplicates() == 0 ? "" : ", " + content.duplicates() + " duplicate rows skipped");
        subscriptionFileLabel.setText("File: " + source + " (" + summary + ")");
        log("Loaded " + summary + " from " + source);
    }

    private void createSubscriptionTemplate() {
        FileChooser chooser = xlsxChooser("Save subscription template");
        chooser.setInitialFileName("subscription-template.xlsx");
        File file = chooser.showSaveDialog(stage);
        if (file == null) return;
        try {
            SubscriptionFile.writeTemplate(file.toPath());
            log("Created subscription template: " + file.getName());
        } catch (Exception exception) {
            showError("Unable to create subscription template", exception.getMessage());
        }
    }

    /** Creates one prepared CDR for every selected Usage and ticked subscription, each with its own Session ID. */
    private List<CdrRow> prepareForSubscriptions() {
        if (sessionIdMode.getValue() == SessionIdMode.EXACT) {
            throw new IllegalArgumentException("Each subscription needs its own Session ID. Choose Auto generate or Auto generate with prefix.");
        }
        List<CdrRow> usages = rows.stream().filter(row -> row.hasCurl() && row.selected.get()).toList();
        if (usages.isEmpty()) throw new IllegalArgumentException("Select at least one CDR in the Usages tab.");
        List<SubscriptionRow> targets = subscriptions.stream().filter(row -> row.selected().get()).toList();
        if (targets.isEmpty()) throw new IllegalArgumentException("Tick at least one subscription in the Subscriptions tab.");
        List<CdrRow> prepared = new ArrayList<>();
        for (SubscriptionRow target : targets) {
            for (CdrRow usage : usages) {
                CdrRow row = usage.forSubscription(target);
                prepare(row);
                prepared.add(row);
            }
        }
        subscriptionResults.setAll(prepared);
        return prepared;
    }

    private void prepareRows() {
        try {
            assertCommonConfiguration();
            resetRunState();
            if (sendToSubscriptions.isSelected()) {
                int count = prepareForSubscriptions().size();
                resultLabel.setText(count + " CDRs ready");
                log("Prepared " + count + " cURLs for the ticked subscriptions. See the Results by subscription tab.");
                return;
            }
            int prepared = 0;
            for (CdrRow row : rows.stream().filter(CdrRow::hasCurl).toList()) {
                prepare(row);
                prepared++;
            }
            resultLabel.setText(prepared + " CDRs ready");
            log("Applied configuration to " + prepared + " cURLs and generated check SQL.");
        } catch (IllegalArgumentException exception) {
            showError("Missing or invalid configuration", exception.getMessage());
        }
    }

    private void assertCommonConfiguration() {
        if (rows.isEmpty()) throw new IllegalArgumentException("No CDRs are available to process.");
        if (sessionIdMode.getValue() != SessionIdMode.AUTO && sessionIdValue.getText().isBlank()) {
            throw new IllegalArgumentException("Enter a Session ID or prefix for the selected Session ID mode.");
        }
    }

    private DatabaseVerifier.Config databaseConfig() {
        try {
            return new DatabaseVerifier.Config(databaseHost.getText(), Integer.parseInt(databasePort.getText().trim()),
                    databaseName.getText(), databaseSchema.getText().trim(), databaseUser.getText(), databasePassword.getText());
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException("Database port must be a whole number.");
        }
    }

    private void testDatabaseConnection() {
        final DatabaseVerifier.Config config;
        try {
            config = databaseConfig();
        } catch (IllegalArgumentException exception) {
            showError("Invalid database configuration", exception.getMessage());
            return;
        }
        Task<Void> task = new Task<>() {
            @Override protected Void call() throws Exception {
                DatabaseVerifier.testConnection(config);
                return null;
            }
        };
        task.setOnSucceeded(event -> {
            log("Read-only database connection verified.");
            Alert alert = new Alert(Alert.AlertType.INFORMATION, "The application successfully ran SELECT 1 using a read-only connection.", ButtonType.OK);
            alert.setHeaderText("Database connection verified");
            alert.showAndWait();
        });
        task.setOnFailed(event -> showError("Unable to connect to database", task.getException().getMessage()));
        new Thread(task, "database-connection-test").start();
    }

    private void prepare(CdrRow row) {
        CdrType type = CdrType.fromCurl(row.originalCurl);
        if (type == null) {
            row.status.set("Unrecognized data/session/event endpoint");
            throw new IllegalArgumentException("Usage '" + row.usage.get() + "' has no /data, /session or /event endpoint.");
        }
        IdFields groupIds = ids.get(type);
        CurlDefaults defaults = defaultsFrom(row.originalCurl);
        String customerId = row.useToolConfig.get()
                ? configuredOrDefault(groupIds.customerId.getText(), defaults.customerId)
                : defaults.customerId;
        String subscriptionId = row.useToolConfig.get()
                ? configuredOrDefault(groupIds.subscriptionId.getText(), defaults.subscriptionId)
                : defaults.subscriptionId;
        if (!row.subscriptionId.get().isEmpty()) {
            customerId = row.customerId.get();
            subscriptionId = row.subscriptionId.get();
        }
        String configuredAccessKey = row.useToolConfig.get()
                ? configuredOrDefault(accessKey.getText(), defaults.accessKey)
                : defaults.accessKey;
        String now = ISO_MILLIS.format(Instant.now());
        String session = sessionIdForRun();
        String curl = rewriteCurl(row.originalCurl, type, customerId, subscriptionId, configuredAccessKey, now, session);
        row.type.set(type.display);
        row.sessionId.set(session);
        row.preparedCurl = curl;
        row.request.set(curl);
        row.sqlCheck = sqlFor(row.usage.get(), session, clientId.getText().trim());
        row.status.set("Ready");
        row.result.set("Not run");
        row.response.set("");
    }

    private String sessionIdForRun() {
        return switch (sessionIdMode.getValue()) {
            case AUTO -> uniqueSessionId();
            case EXACT -> sessionIdValue.getText().trim();
            case PREFIX -> sessionIdValue.getText().trim() + "-" + uniqueSessionId();
        };
    }

    private CurlDefaults defaultsFrom(String curl) {
        Matcher pathMatcher = CUSTOMER_SUBSCRIPTION.matcher(curl);
        if (!pathMatcher.find()) throw new IllegalArgumentException("The cURL does not contain a customers/subscriptions URL.");
        Matcher keyMatcher = ACCESS_KEY_VALUE.matcher(curl);
        if (!keyMatcher.find() || keyMatcher.group(1).trim().isEmpty()) {
            throw new IllegalArgumentException("The cURL does not contain an accessKey header.");
        }
        return new CurlDefaults(pathMatcher.group(1), pathMatcher.group(2), keyMatcher.group(1).trim());
    }

    private String configuredOrDefault(String configuredValue, String defaultValue) {
        return configuredValue == null || configuredValue.isBlank() ? defaultValue : configuredValue.trim();
    }

    private String rewriteCurl(String original, CdrType type, String customer, String subscription, String key, String now, String session) {
        Matcher pathMatcher = CUSTOMER_SUBSCRIPTION.matcher(original);
        if (!pathMatcher.find()) throw new IllegalArgumentException("The cURL does not contain a customers/subscriptions URL.");
        String curl = pathMatcher.replaceFirst("/customers/" + Matcher.quoteReplacement(customer)
                + "/subscriptions/" + Matcher.quoteReplacement(subscription) + "/charge/offline/" + type.endpoint);
        Matcher keyMatcher = ACCESS_KEY.matcher(curl);
        if (!keyMatcher.find()) throw new IllegalArgumentException("The cURL does not contain an accessKey header.");
        curl = keyMatcher.replaceFirst("$1" + Matcher.quoteReplacement(key) + "$2");
        curl = replaceJsonField(curl, "sessionBeginTimeStamp", now);
        curl = replaceJsonField(curl, "startTime", now);
        curl = replaceJsonField(curl, "sessionId", session);
        return curl;
    }

    private String replaceJsonField(String curl, String key, String value) {
        Pattern pattern = Pattern.compile(String.format(JSON_STRING.pattern(), Pattern.quote(key)));
        Matcher matcher = pattern.matcher(curl);
        if (!matcher.find()) throw new IllegalArgumentException("The cURL does not contain the JSON field '" + key + "'.");
        return matcher.replaceFirst("$1" + Matcher.quoteReplacement(value) + "$2");
    }

    private String uniqueSessionId() {
        return "cdr-" + DateTimeFormatter.ofPattern("yyyyMMddHHmmssSSS").withZone(ZoneOffset.UTC).format(Instant.now())
                + "-" + SESSION_SEQUENCE.incrementAndGet() + "-" + UUID.randomUUID().toString().substring(0, 8);
    }

    private void simulateSelected() {
        try {
            assertCommonConfiguration();
            List<CdrRow> selected = rows.stream().filter(row -> row.hasCurl() && row.selected.get()).toList();
            if (selected.isEmpty()) throw new IllegalArgumentException("Select at least one CDR to simulate.");
            // Null when database verification is turned off.
            DatabaseVerifier.Config databaseConfig = verifyInDatabase.isSelected() ? databaseConfig() : null;
            String verificationClient = clientId.getText().trim();
            if (databaseConfig != null) {
                validateVerificationClient(verificationClient);
                selected.forEach(this::assertExpectedValues);
            }
            resetRunState();
            final List<CdrRow> toSend;
            String scope = "";
            if (sendToSubscriptions.isSelected()) {
                toSend = prepareForSubscriptions();
                scope = " (" + selected.size() + " usages x " + toSend.size() / selected.size() + " subscriptions)";
            } else {
                selected.forEach(this::prepare);
                toSend = selected;
            }
            Alert confirmation = new Alert(Alert.AlertType.CONFIRMATION,
                    "The tool will send " + toSend.size() + " cURLs" + scope + " to the environment in the file."
                            + (databaseConfig == null ? " Results will not be verified in the database." : "") + " Continue?",
                    ButtonType.CANCEL, ButtonType.OK);
            confirmation.setHeaderText("Confirm CDR simulation");
            if (confirmation.showAndWait().orElse(ButtonType.CANCEL) != ButtonType.OK) return;
            runSimulation(toSend, databaseConfig, verificationClient);
        } catch (IllegalArgumentException exception) {
            showError("Unable to simulate", exception.getMessage());
        }
    }

    private void validateVerificationClient(String verificationClient) {
        if (verificationClient.isBlank()) return;
        try {
            if (Long.parseLong(verificationClient) == 1130L) {
                throw new IllegalArgumentException("Client ID must be different from 1130 for database verification.");
            }
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException("Client ID must be a whole number for database verification.");
        }
    }

    private void assertExpectedValues(CdrRow row) {
        expectedNumber(row.expectedInew.get(), "Expected iNew", row.usage.get());
        expectedNumber(row.expectedAax.get(), "Expected AAX", row.usage.get());
    }

    private BigDecimal expectedNumber(String text, String field, String usage) {
        if (text == null || text.isBlank()) return null;
        try {
            return new BigDecimal(text.replace(",", "").trim());
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException(field + " for Usage '" + usage + "' must be numeric.");
        }
    }

    private void resetRunState() {
        for (CdrRow row : rows) {
            row.sessionId.set("");
            row.preparedCurl = null;
            row.request.set("");
            row.response.set("");
            row.sqlCheck = "";
            row.databaseCheck.set("");
            if (row.hasCurl()) {
                row.status.set("Not run");
                row.result.set("Not run");
            } else {
                row.status.set("Missing cURL");
                row.result.set("Not available");
            }
        }
    }

    private void stopSimulation() {
        if (stopRequested) return;
        stopRequested = true;
        resultLabel.setText("Stopping");
        log("Stop requested. No more CDRs will be sent.");
    }

    /** Waits up to 45 seconds for the response, or up to 5 more seconds once Stop is requested. */
    private boolean waitForCurl(Process process) throws InterruptedException {
        long deadline = System.nanoTime() + TimeUnit.SECONDS.toNanos(45);
        boolean shortened = false;
        while (!process.waitFor(200, TimeUnit.MILLISECONDS)) {
            if (stopRequested && !shortened) {
                deadline = Math.min(deadline, System.nanoTime() + TimeUnit.SECONDS.toNanos(5));
                shortened = true;
            }
            if (System.nanoTime() >= deadline) return false;
        }
        return true;
    }

    private String summarize(List<CdrRow> simulated) {
        StringJoiner summary = new StringJoiner(", ");
        for (String result : List.of("Success", "Sent", "Failed", "Unknown", "Not sent")) {
            long count = simulated.stream().filter(row -> result.equals(row.result.get())).count();
            if (count > 0) summary.add(count + " " + result.toLowerCase(Locale.ROOT) + ("Sent".equals(result) ? " (not verified)" : ""));
        }
        return summary.toString();
    }

    private void runSimulation(List<CdrRow> selected, DatabaseVerifier.Config databaseConfig, String verificationClient) {
        Task<Void> task = new Task<>() {
            @Override protected Void call() {
                try {
                    if (databaseConfig != null) DatabaseVerifier.testConnection(databaseConfig);
                } catch (Exception exception) {
                    Platform.runLater(() -> selected.forEach(row -> {
                        row.status.set("Database connection failed");
                        row.result.set("Failed");
                        row.databaseCheck.set(exception.getMessage());
                    }));
                    return null;
                }
                Set<Long> claimedRawIds = new HashSet<>();
                for (CdrRow row : selected) {
                    if (stopRequested) {
                        Platform.runLater(() -> { row.status.set("Stopped before sending"); row.result.set("Not sent"); });
                        continue;
                    }
                    Platform.runLater(() -> { row.status.set("Sending"); row.result.set("Checking"); });
                    CurlProcess curlProcess = null;
                    try {
                        curlProcess = startCurlProcess(row.preparedCurl);
                        Process process = curlProcess.process();
                        boolean complete = waitForCurl(process);
                        boolean stopped = !complete && stopRequested;
                        if (!complete) {
                            // Do not read the output here: a hung cURL would block the rest of the batch.
                            process.descendants().forEach(ProcessHandle::destroyForcibly);
                            process.destroyForcibly();
                            process.waitFor(2, TimeUnit.SECONDS);
                        }
                        String response = complete ? readLimited(process.getInputStream(), 4_000) 
                                : stopped ? "Stopped before a response arrived. The server may still have received this CDR."
                                : "No response within 45 seconds.";
                        if (!complete) {
                            Platform.runLater(() -> { row.status.set(stopped ? "Stopped while sending" : "Timed out"); row.result.set(stopped ? "Unknown" : "Failed"); row.response.set(response); });
                        } else {
                            int exit = process.exitValue();
                            boolean responseAccepted = exit == 0 && RESPONSE_DETAIL_OK.matcher(response).find();
                            if (!responseAccepted) {
                                Platform.runLater(() -> {
                                    row.status.set(exit == 0 ? "Response rejected" : "cURL error (" + exit + ")");
                                    row.result.set("Failed");
                                    row.response.set(response);
                                });
                            } else if (databaseConfig == null) {
                                Platform.runLater(() -> {
                                    row.status.set("Accepted, not verified");
                                    row.result.set("Sent");
                                    row.response.set(response);
                                    row.databaseCheck.set("Not checked: database verification is off.");
                                });
                            } else {
                                Platform.runLater(() -> {
                                    row.status.set("Verifying database");
                                    row.response.set(response);
                                });
                                DatabaseVerifier.Verification verification = waitForDatabaseVerification(databaseConfig, row, verificationClient, claimedRawIds);
                                boolean checkStopped = !verification.passed() && stopRequested;
                                Platform.runLater(() -> {
                                    row.databaseCheck.set(verification.summary());
                                    if (checkStopped) {
                                        row.status.set("Accepted, verification stopped");
                                        row.result.set("Sent");
                                        return;
                                    }
                                    row.status.set(verification.passed() ? "Verified" : "Database verification failed");
                                    row.result.set(verification.passed() ? "Success" : "Failed");
                                });
                            }
                        }
                    } catch (Exception exception) {
                        Platform.runLater(() -> {
                            row.status.set("Simulation or database check failed");
                            row.result.set("Failed");
                            row.response.set(exception.getMessage());
                            row.databaseCheck.set(exception.getMessage());
                        });
                    } finally {
                        if (curlProcess != null) curlProcess.deleteScript();
                    }
                }
                return null;
            }
        };
        task.setOnSucceeded(event -> {
            simulationRunning.set(false);
            resultLabel.setText((stopRequested ? "Stopped: " : "") + summarize(selected));
            log("Simulation " + (stopRequested ? "stopped" : "completed") + " for " + selected.size() + " CDRs: " + summarize(selected) + ". Export Excel to get the check SQL.");
        });
        task.setOnFailed(event -> {
            simulationRunning.set(false);
            showError("Simulation error", task.getException().getMessage());
        });
        stopRequested = false;
        simulationRunning.set(true);
        resultLabel.setText("Simulating " + selected.size() + " CDRs");
        new Thread(task, "cdr-simulation").start();
    }

    private DatabaseVerifier.Verification waitForDatabaseVerification(DatabaseVerifier.Config databaseConfig, CdrRow row, String verificationClient,
                                                                       Set<Long> claimedRawIds) throws SQLException, InterruptedException {
        BigDecimal expectedInew = expectedNumber(row.expectedInew.get(), "Expected iNew", row.usage.get());
        BigDecimal expectedAax = expectedNumber(row.expectedAax.get(), "Expected AAX", row.usage.get());
        DatabaseVerifier.Verification latest = null;
        for (int attempt = 1; attempt <= 30; attempt++) {
            latest = DatabaseVerifier.verify(databaseConfig, row.sessionId.get(), verificationClient, expectedInew, expectedAax, claimedRawIds);
            if (latest.passed()) {
                claimedRawIds.add(latest.rawId());
                return latest;
            }
            if (stopRequested) return latest;
            if (attempt < 30) Thread.sleep(1_000);
        }
        return latest;
    }

    private boolean isWindows() {
        return System.getProperty("os.name").toLowerCase(Locale.ROOT).contains("win");
    }

    private CurlProcess startCurlProcess(String curl) throws IOException {
        if (!isWindows()) {
            return new CurlProcess(new ProcessBuilder("/bin/zsh", "-lc", curl).redirectErrorStream(true).start(), null);
        }

        File gitBash = findGitBash();
        if (gitBash != null) {
            Path script = Files.createTempFile("mercury-cdr-", ".sh");
            try {
                Files.writeString(script, "#!/usr/bin/env bash\n" + curl + "\n", StandardCharsets.UTF_8);
                Process process = new ProcessBuilder(gitBash.getAbsolutePath(), "-l", script.toString())
                        .redirectErrorStream(true)
                        .start();
                return new CurlProcess(process, script);
            } catch (IOException exception) {
                Files.deleteIfExists(script);
                throw exception;
            }
        }

        List<String> arguments = splitCurlArguments(curl);
        if (arguments.isEmpty() || !("curl".equalsIgnoreCase(arguments.get(0)) || "curl.exe".equalsIgnoreCase(arguments.get(0)))) {
            throw new IOException("The cURL command must begin with curl.");
        }
        arguments.set(0, "curl.exe");
        return new CurlProcess(new ProcessBuilder(arguments).redirectErrorStream(true).start(), null);
    }

    private File findGitBash() {
        String[] roots = {System.getenv("ProgramFiles"), System.getenv("ProgramW6432"), "C:\\Program Files"};
        for (String root : roots) {
            if (root == null || root.isBlank()) continue;
            File gitBash = new File(root, "Git\\bin\\bash.exe");
            if (gitBash.isFile()) return gitBash;
        }
        return null;
    }

    /** Splits the expected single cURL command while preserving its quoted JSON body. */
    private List<String> splitCurlArguments(String command) throws IOException {
        List<String> arguments = new ArrayList<>();
        StringBuilder current = new StringBuilder();
        boolean inSingleQuote = false;
        boolean inDoubleQuote = false;
        boolean escaped = false;

        for (int index = 0; index < command.length(); index++) {
            char character = command.charAt(index);
            if (escaped) {
                if (character != '\n' && character != '\r') current.append(character);
                escaped = false;
                continue;
            }
            if (!inSingleQuote && character == '\\') {
                escaped = true;
                continue;
            }
            if (!inDoubleQuote && character == '\'') {
                inSingleQuote = !inSingleQuote;
                continue;
            }
            if (!inSingleQuote && character == '"') {
                inDoubleQuote = !inDoubleQuote;
                continue;
            }
            if (!inSingleQuote && !inDoubleQuote && Character.isWhitespace(character)) {
                if (!current.isEmpty()) {
                    arguments.add(current.toString());
                    current.setLength(0);
                }
                continue;
            }
            current.append(character);
        }
        if (escaped || inSingleQuote || inDoubleQuote) {
            throw new IOException("The cURL command has an unclosed quote or escape character.");
        }
        if (!current.isEmpty()) arguments.add(current.toString());
        return arguments;
    }

    private record CurlProcess(Process process, Path script) {
        private void deleteScript() {
            if (script == null) return;
            try {
                Files.deleteIfExists(script);
            } catch (IOException ignored) {
                script.toFile().deleteOnExit();
            }
        }
    }

    private String readLimited(InputStream input, int limit) throws IOException {
        byte[] bytes = input.readAllBytes();
        String text = new String(bytes, StandardCharsets.UTF_8);
        return text.length() <= limit ? text : text.substring(0, limit) + " ...(truncated)";
    }

    private void exportResults() {
        boolean bySubscription = sendToSubscriptions.isSelected();
        List<CdrRow> exported = bySubscription ? subscriptionResults : rows;
        if (exported.isEmpty()) {
            showError("No data", bySubscription ? "Prepare or simulate the ticked subscriptions before exporting." : "Import Excel before exporting.");
            return;
        }
        FileChooser chooser = xlsxChooser("Export Excel results");
        chooser.setInitialFileName("cdr-simulation-result.xlsx");
        File file = chooser.showSaveDialog(stage);
        if (file == null) return;
        try {
            writeResults(file.toPath(), exported, bySubscription);
            log("Exported results: " + file.getName());
        } catch (Exception exception) {
            showError("Unable to export Excel", exception.getMessage());
        }
    }

    private void writeResults(Path target, List<CdrRow> exported, boolean bySubscription) throws IOException {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("CDR Results");
            String[] headers = {"Usage", "Data Usage", "Unit", "Expected iNew", "Expected AAX", "Database Check", "SQL Check", "Request", "Note", "Configuration Source", "Type", "Session ID", "Status", "Result", "Response"};
            int resultColumns = headers.length;
            if (bySubscription) {
                headers = Arrays.copyOf(headers, resultColumns + 2);
                headers[resultColumns] = "Customer ID";
                headers[resultColumns + 1] = "Subscription ID";
            }
            Row header = sheet.createRow(0);
            CellStyle style = workbook.createCellStyle();
            Font font = workbook.createFont(); font.setBold(true); style.setFont(font);
            CellStyle successStyle = resultStyle(workbook, IndexedColors.LIGHT_GREEN, IndexedColors.DARK_GREEN);
            CellStyle failureStyle = resultStyle(workbook, IndexedColors.ROSE, IndexedColors.DARK_RED);
            for (int i = 0; i < headers.length; i++) { org.apache.poi.ss.usermodel.Cell cell = header.createCell(i); cell.setCellValue(headers[i]); cell.setCellStyle(style); }
            int index = 1;
            for (CdrRow row : exported) {
                Row line = sheet.createRow(index++);
                line.createCell(0).setCellValue(row.usage.get());
                line.createCell(1).setCellValue(row.dataUsage.get());
                line.createCell(2).setCellValue(row.unit.get());
                line.createCell(3).setCellValue(row.expectedInew.get());
                line.createCell(4).setCellValue(row.expectedAax.get());
                line.createCell(5).setCellValue(row.databaseCheck.get());
                line.createCell(6).setCellValue(row.sqlCheck);
                line.createCell(7).setCellValue(row.request.get());
                line.createCell(8).setCellValue(row.note.get());
                line.createCell(9).setCellValue(bySubscription ? "Subscription file" : row.useToolConfig.get() ? "Tool configuration" : "Original cURL");
                line.createCell(10).setCellValue(row.type.get());
                line.createCell(11).setCellValue(row.sessionId.get());
                line.createCell(12).setCellValue(row.status.get());
                org.apache.poi.ss.usermodel.Cell resultCell = line.createCell(13);
                resultCell.setCellValue(row.result.get());
                if ("Success".equals(row.result.get())) resultCell.setCellStyle(successStyle);
                if ("Failed".equals(row.result.get())) resultCell.setCellStyle(failureStyle);
                line.createCell(14).setCellValue(row.response.get());
                if (bySubscription) {
                    line.createCell(resultColumns).setCellValue(row.customerId.get());
                    line.createCell(resultColumns + 1).setCellValue(row.subscriptionId.get());
                }
            }
            sheet.createFreezePane(0, 1);
            sheet.setColumnWidth(0, 40 * 256);
            sheet.setColumnWidth(1, 16 * 256);
            sheet.setColumnWidth(2, 12 * 256);
            sheet.setColumnWidth(3, 18 * 256);
            sheet.setColumnWidth(4, 18 * 256);
            sheet.setColumnWidth(5, 70 * 256);
            sheet.setColumnWidth(6, 95 * 256);
            sheet.setColumnWidth(7, 120 * 256);
            sheet.setColumnWidth(8, 42 * 256);
            sheet.setColumnWidth(9, 24 * 256);
            sheet.setColumnWidth(10, 14 * 256);
            sheet.setColumnWidth(11, 38 * 256);
            sheet.setColumnWidth(12, 28 * 256);
            sheet.setColumnWidth(13, 16 * 256);
            sheet.setColumnWidth(14, 65 * 256);
            writeBatchCheckSheet(workbook, style, exported);
            try (OutputStream output = Files.newOutputStream(target)) { workbook.write(output); }
        }
    }

    private void writeBatchCheckSheet(Workbook workbook, CellStyle headerStyle, List<CdrRow> exported) {
        List<CdrRow> preparedRows = exported.stream()
                .filter(row -> !row.sessionId.get().isBlank() && !"Not sent".equals(row.result.get()))
                .toList();
        Sheet batchSheet = workbook.createSheet("Batch Check");
        Row header = batchSheet.createRow(0);
        org.apache.poi.ss.usermodel.Cell headerCell = header.createCell(0);
        headerCell.setCellValue("Batch SQL Check");
        headerCell.setCellStyle(headerStyle);

        CellStyle queryStyle = workbook.createCellStyle();
        queryStyle.setWrapText(true);
        queryStyle.setVerticalAlignment(VerticalAlignment.TOP);
        int index = 1;
        for (String query : batchQueries(preparedRows, clientId.getText().trim())) {
            Row queryRow = batchSheet.createRow(index++);
            queryRow.createCell(0).setCellValue(query);
            queryRow.setHeightInPoints(409); // Excel's maximum row height
            queryRow.getCell(0).setCellStyle(queryStyle);
        }
        batchSheet.setColumnWidth(0, 150 * 256);
        batchSheet.createFreezePane(0, 1);
    }

    /** Splits the batch check into several complete queries when one would not fit in an Excel cell. */
    private List<String> batchQueries(List<CdrRow> preparedRows, String configuredClient) {
        String query = batchSqlFor(preparedRows, configuredClient);
        if (preparedRows.size() < 2 || query.length() <= SpreadsheetVersion.EXCEL2007.getMaxTextLength()) return List.of(query);
        int middle = preparedRows.size() / 2;
        List<String> queries = new ArrayList<>(batchQueries(preparedRows.subList(0, middle), configuredClient));
        queries.addAll(batchQueries(preparedRows.subList(middle, preparedRows.size()), configuredClient));
        return queries;
    }

    private String sqlFor(String usage, String session, String configuredClient) {
        String expectedClients = configuredClient.isBlank()
                ? "one client other than '1130' and client '1130'"
                : "dc.client = '" + sqlEscape(configuredClient) + "' and '1130'";
        return "-- Expected: 2 rows; " + expectedClients + "\n"
                + "select dc.id,\n       ds.status,\n       dc.ref_id,\n       ccir.session_id,\n       ccir.location_zone,\n       ccir.destination_zone,\n       ccir.location_network,\n       bu.usage,\n       dc.client\n"
                + "from d_cdrs dc\n"
                + "join d_services ds on dc.service = ds.id\n"
                + "join c_cdr_inew_raw ccir on ccir.id = dc.ref_id\n"
                + "left join d_usage du on dc.usage = du.id\n"
                + "left join b_usage bu on bu.id = du.usage\n"
                + "where dc.ref_id is not null\n"
                + "  and ccir.session_id = '" + sqlEscape(session) + "'\n"
                + "  and bu.usage = '" + sqlEscape(usage) + "'\n"
                + "order by dc.ref_id desc, dc.client;";
    }

    private String batchSqlFor(List<CdrRow> preparedRows, String configuredClient) {
        if (preparedRows.isEmpty()) {
            return "-- No CDR session IDs have been generated yet. Select Prepare cURL and SQL or simulate at least one CDR first.";
        }
        boolean hasConfiguredClient = !configuredClient.isBlank();
        String clientPredicate = hasConfiguredClient
                ? "client::text = '" + sqlEscape(configuredClient) + "'"
                : "client::text <> '1130'";
        String configuredClientLabel = hasConfiguredClient ? configuredClient : "ANY_NON_1130_CLIENT";
        String missingClientIssue = hasConfiguredClient ? "MISSING_CONFIGURED_CLIENT" : "MISSING_NON_1130_CLIENT";
        String missingBothIssue = hasConfiguredClient ? "MISSING_CONFIGURED_CLIENT_AND_1130" : "MISSING_NON_1130_CLIENT_AND_1130";
        String values = preparedRows.stream()
                .map(row -> "        ('" + sqlEscape(row.sessionId.get()) + "', '" + sqlEscape(row.usage.get()) + "')")
                .reduce((first, second) -> first + ",\n" + second)
                .orElseThrow();
        return "-- Returns only exceptions: no CDR created, required client missing, or client 1130 missing.\n"
                + "WITH expected_cdr (session_id, usage) AS (\n"
                + "    VALUES\n" + values + "\n"
                + "),\n"
                + "actual_cdr AS (\n"
                + "    SELECT e.session_id, e.usage, actual.id, actual.ref_id, actual.client\n"
                + "    FROM expected_cdr e\n"
                + "    LEFT JOIN c_cdr_inew_raw ccir\n"
                + "      ON ccir.session_id::text = e.session_id::text\n"
                + "    LEFT JOIN (\n"
                + "        SELECT dc.id, dc.ref_id, dc.client, bu.usage\n"
                + "        FROM aax2.d_cdrs dc\n"
                + "        LEFT JOIN d_usage du ON dc.usage = du.id\n"
                + "        LEFT JOIN b_usage bu ON bu.id = du.usage\n"
                + "    ) actual ON actual.ref_id = ccir.id\n"
                + "            AND actual.usage = e.usage\n"
                + ")\n"
                + "SELECT session_id,\n"
                + "       usage,\n"
                + "       '" + sqlEscape(configuredClientLabel) + "' AS configured_client,\n"
                + "       COALESCE(string_agg(DISTINCT ref_id::text, ', '), '') AS ref_ids,\n"
                + "       COUNT(id) AS cdr_count,\n"
                + "       COUNT(id) FILTER (WHERE " + clientPredicate + ") AS configured_client_cdr_count,\n"
                + "       COUNT(id) FILTER (WHERE client::text = '1130') AS client_1130_cdr_count,\n"
                + "       CASE\n"
                + "         WHEN COUNT(id) = 0 THEN 'NO_CDR_CREATED'\n"
                + "         WHEN COUNT(id) FILTER (WHERE " + clientPredicate + ") = 0\n"
                + "          AND COUNT(id) FILTER (WHERE client::text = '1130') = 0 THEN '" + missingBothIssue + "'\n"
                + "         WHEN COUNT(id) FILTER (WHERE " + clientPredicate + ") = 0 THEN '" + missingClientIssue + "'\n"
                + "         WHEN COUNT(id) FILTER (WHERE client::text = '1130') = 0 THEN 'MISSING_1130'\n"
                + "       END AS issue\n"
                + "FROM actual_cdr\n"
                + "GROUP BY session_id, usage\n"
                + "HAVING COUNT(id) = 0\n"
                + "    OR COUNT(id) FILTER (WHERE " + clientPredicate + ") = 0\n"
                + "    OR COUNT(id) FILTER (WHERE client::text = '1130') = 0\n"
                + "ORDER BY session_id, usage;";
    }

    private CellStyle resultStyle(Workbook workbook, IndexedColors fill, IndexedColors fontColor) {
        CellStyle style = workbook.createCellStyle();
        style.setFillForegroundColor(fill.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        Font font = workbook.createFont();
        font.setBold(true);
        font.setColor(fontColor.getIndex());
        style.setFont(font);
        return style;
    }

    private String sqlEscape(String value) { return value.replace("'", "''"); }

    private FileChooser xlsxChooser(String title) {
        FileChooser chooser = new FileChooser();
        chooser.setTitle(title);
        chooser.getExtensionFilters().add(new FileChooser.ExtensionFilter("Excel (*.xlsx)", "*.xlsx"));
        return chooser;
    }

    private void log(String message) { logArea.appendText(ISO_MILLIS.format(Instant.now()) + "  " + message + System.lineSeparator()); }

    private void showError(String title, String detail) {
        Alert alert = new Alert(Alert.AlertType.ERROR, detail == null ? "Unknown error" : detail, ButtonType.OK);
        alert.setHeaderText(title);
        alert.showAndWait();
    }

    private enum CdrType {
        DATA("data", "Data"), SESSION("session", "Session"), EVENT("event", "Event");
        private final String endpoint;
        private final String display;
        CdrType(String endpoint, String display) { this.endpoint = endpoint; this.display = display; }
        static CdrType fromCurl(String curl) {
            Matcher matcher = ENDPOINT.matcher(curl);
            if (!matcher.find()) return null;
            return switch (matcher.group(1).toLowerCase(Locale.ROOT)) { case "data" -> DATA; case "session" -> SESSION; default -> EVENT; };
        }
    }

    private enum SessionIdMode {
        AUTO("Auto generate"),
        EXACT("Use exact Session ID"),
        PREFIX("Auto generate with prefix");

        private final String display;

        SessionIdMode(String display) { this.display = display; }

        @Override
        public String toString() { return display; }
    }

    private static final class IdFields {
        private final TextField customerId = new TextField();
        private final TextField subscriptionId = new TextField();
    }

    private record CurlDefaults(String customerId, String subscriptionId, String accessKey) { }

    private record ImportedSheet(Path file, String sheet) {
        @Override
        public String toString() { return file.getFileName() + " / " + sheet; }
    }

    private record SubscriptionRow(BooleanProperty selected, String customerId, String subscriptionId) { }

    private static final class CdrRow {
        /** Set only on the copies sent to imported subscriptions. */
        private final StringProperty customerId = new SimpleStringProperty("");
        private final StringProperty subscriptionId = new SimpleStringProperty("");
        private final BooleanProperty selected = new SimpleBooleanProperty(true);
        private final BooleanProperty useToolConfig = new SimpleBooleanProperty(true);
        private final StringProperty usage = new SimpleStringProperty("");
        private final StringProperty note = new SimpleStringProperty("");
        private final StringProperty dataUsage = new SimpleStringProperty("");
        private final StringProperty unit = new SimpleStringProperty("");
        private final StringProperty expectedInew = new SimpleStringProperty("");
        private final StringProperty expectedAax = new SimpleStringProperty("");
        private final StringProperty type = new SimpleStringProperty("");
        private final StringProperty sessionId = new SimpleStringProperty("");
        private final StringProperty status = new SimpleStringProperty("Not configured");
        private final StringProperty result = new SimpleStringProperty("Not run");
        private final StringProperty request = new SimpleStringProperty("");
        private final StringProperty response = new SimpleStringProperty("");
        private final StringProperty databaseCheck = new SimpleStringProperty("");
        private final String originalCurl;
        private final boolean hasCurl;
        private String preparedCurl;
        private String sqlCheck = "";
        private CdrRow(String usage, String originalCurl, String note, String dataUsage, String unit, String expectedInew, String expectedAax) {
            this.usage.set(usage);
            this.originalCurl = originalCurl;
            this.note.set(note);
            this.dataUsage.set(dataUsage);
            this.unit.set(unit);
            this.expectedInew.set(expectedInew);
            this.expectedAax.set(expectedAax);
            this.hasCurl = !originalCurl.isBlank();
            this.selected.set(hasCurl);
            CdrType detected = CdrType.fromCurl(originalCurl);
            this.type.set(hasCurl && detected != null ? detected.display : "No cURL");
            if (!hasCurl) {
                this.status.set("Missing cURL");
                this.result.set("Not available");
            }
        }
        private CdrRow forSubscription(SubscriptionRow target) {
            CdrRow copy = new CdrRow(usage.get(), originalCurl, note.get(), dataUsage.get(), unit.get(), expectedInew.get(), expectedAax.get());
            copy.useToolConfig.set(useToolConfig.get());
            copy.customerId.set(target.customerId());
            copy.subscriptionId.set(target.subscriptionId());
            return copy;
        }
        BooleanProperty selectedProperty() { return selected; }
        BooleanProperty useToolConfigProperty() { return useToolConfig; }
        boolean hasCurl() { return hasCurl; }
        StringProperty usageProperty() { return usage; }
        StringProperty noteProperty() { return note; }
        StringProperty dataUsageProperty() { return dataUsage; }
        StringProperty unitProperty() { return unit; }
        StringProperty expectedInewProperty() { return expectedInew; }
        StringProperty expectedAaxProperty() { return expectedAax; }
        StringProperty typeProperty() { return type; }
        StringProperty sessionIdProperty() { return sessionId; }
        StringProperty statusProperty() { return status; }
        StringProperty resultProperty() { return result; }
        StringProperty requestProperty() { return request; }
        StringProperty responseProperty() { return response; }
        StringProperty databaseCheckProperty() { return databaseCheck; }
    }

    public static void main(String[] args) { launch(args); }
}
