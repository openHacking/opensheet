import com.sun.star.beans.PropertyValue;
import com.sun.star.beans.XPropertySet;
import com.sun.star.bridge.UnoUrlResolver;
import com.sun.star.comp.helper.Bootstrap;
import com.sun.star.connection.NoConnectException;
import com.sun.star.datatransfer.DataFlavor;
import com.sun.star.datatransfer.UnsupportedFlavorException;
import com.sun.star.datatransfer.XTransferable;
import com.sun.star.datatransfer.XTransferableSupplier;
import com.sun.star.frame.XComponentLoader;
import com.sun.star.frame.XDesktop;
import com.sun.star.frame.XModel;
import com.sun.star.lang.Locale;
import com.sun.star.lib.uno.helper.WeakBase;
import com.sun.star.sheet.XCellRangeData;
import com.sun.star.sheet.XCellRangeAddressable;
import com.sun.star.sheet.XSheetCellRange;
import com.sun.star.sheet.XSpreadsheet;
import com.sun.star.sheet.XSpreadsheetDocument;
import com.sun.star.table.CellContentType;
import com.sun.star.text.XTextRange;
import com.sun.star.uno.Type;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;
import com.sun.star.util.XMergeable;
import com.sun.star.util.XNumberFormatsSupplier;
import com.sun.star.view.XSelectionSupplier;
import java.net.InetAddress;
import java.net.ServerSocket;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.util.Comparator;
import java.util.Base64;
import java.util.concurrent.TimeUnit;

/** Verify Calc's clipboard flavors without changing the desktop clipboard. */
class CalcClipboardFixture {
  private static <T> T iface(Class<T> type, Object object) {
    T result = UnoRuntime.queryInterface(type, object);
    if (result == null) throw new IllegalStateException("Missing UNO interface " + type.getName());
    return result;
  }

  public static void main(String[] args) throws Exception {
    if (args.length != 2 && args.length != 3)
      throw new IllegalArgumentException(
          "Pass soffice, a new output prefix and optional HTML to paste, --iso-dates, --custom-numbers, --fractions or --thresholds");
    var html = Path.of(args[1] + ".html");
    var text = Path.of(args[1] + ".tsv");
    var report = Path.of(args[1] + ".readback.tsv");
    var isoDates = args.length == 3 && args[2].equals("--iso-dates");
    var customNumbers = args.length == 3 && args[2].equals("--custom-numbers");
    var fractions = args.length == 3 && args[2].equals("--fractions");
    var thresholds = args.length == 3 && args[2].equals("--thresholds");
    var input = args.length == 3 && !isoDates && !customNumbers && !fractions && !thresholds
        ? Path.of(args[2]) : null;
    if (Files.exists(html) || Files.exists(text) || Files.exists(report))
      throw new IllegalArgumentException("Refusing to overwrite clipboard evidence");
    var temporary = Files.createTempDirectory("opensheet-calc-clipboard-");
    try {
      int port;
      try (var socket = new ServerSocket(0, 1, InetAddress.getByName("127.0.0.1"))) {
        port = socket.getLocalPort();
      }
      var address = "socket,host=127.0.0.1,port=" + port + ";urp;";
      var process = new ProcessBuilder(
          args[0], "-env:UserInstallation=" + temporary.resolve("profile").toUri(),
          "--headless", "--norestore", "--accept=" + address + "StarOffice.ServiceManager")
          .redirectErrorStream(true).redirectOutput(temporary.resolve("soffice.log").toFile())
          .start();
      try {
        verify(process, address, html, text, input, report, isoDates, customNumbers, fractions, thresholds);
      } finally {
        if (!process.waitFor(5, TimeUnit.SECONDS)) process.destroyForcibly().waitFor();
      }
    } finally {
      try (var paths = Files.walk(temporary)) {
        for (var path : paths.sorted(Comparator.reverseOrder()).toList()) Files.delete(path);
      }
    }
  }

  private static void verify(Process process, String address, Path html, Path text,
      Path input, Path report, boolean isoDates, boolean customNumbers, boolean fractions,
      boolean thresholds)
      throws Exception {
    var resolver = UnoUrlResolver.create(Bootstrap.createInitialComponentContext(null));
    XComponentContext remote = null;
    for (int attempt = 0; attempt < 300 && process.isAlive(); attempt++) {
      try {
        remote = iface(XComponentContext.class,
            resolver.resolve("uno:" + address + "StarOffice.ComponentContext"));
        break;
      } catch (NoConnectException unavailable) {
        Thread.sleep(200);
      }
    }
    if (remote == null) throw new IllegalStateException("Could not connect to Calc");
    var desktop = remote.getServiceManager().createInstanceWithContext("com.sun.star.frame.Desktop", remote);
    try {
      var document = iface(XComponentLoader.class, desktop).loadComponentFromURL(
          "private:factory/scalc", "_blank", 0, new PropertyValue[0]);
      var sheets = iface(XSpreadsheetDocument.class, document).getSheets();
      var sheet = iface(XSpreadsheet.class, sheets.getByName(sheets.getElementNames()[0]));
      var view = iface(XModel.class, document).getCurrentController();
      if (input != null) {
        if (!iface(XSelectionSupplier.class, view).select(sheet.getCellRangeByName("A1")))
          throw new IllegalStateException("Calc did not select the paste destination");
        iface(XTransferableSupplier.class, view).insertTransferable(new Html(Files.readString(input)));
        writeReadback(document, sheet, report);
        return;
      }
      var formats = iface(XNumberFormatsSupplier.class, document).getNumberFormats();
      var locale = new Locale("en", "US", "");
      var range = sheet.getCellRangeByName(isoDates || customNumbers || fractions || thresholds
          ? "A1:B5" : "A1:C5");
      if (isoDates) {
        iface(XCellRangeData.class, range).setDataArray(new Object[][] {
          {60.0, "Before March 1900"},
          {61.0, "March 1900"},
          {1462.0, "1904 epoch"},
          {45351.75, "Date with a stored time"},
          {2958465.0, "Last supported day"},
        });
        setFormat(formats, locale, sheet, "A1:A5", "YYYY-MM-DD");
      } else if (customNumbers) {
        iface(XCellRangeData.class, range).setDataArray(new Object[][] {
          {1234.56, "Unit label"},
          {-12.54, "Negative section"},
          {0.0, "Zero section"},
          {1234500.0, "Scaled number"},
          {0.125, "Fourth text section"},
        });
        setFormat(formats, locale, sheet, "A1", "#,##0.00\" kg & net\"");
        setFormat(formats, locale, sheet, "A2:A3", "0.00;(0.0);\"None; yet\"");
        setFormat(formats, locale, sheet, "A4", "0.0,\" K\"");
        setFormat(formats, locale, sheet, "A5", "0.0%;(0.0%);0%;\"Ref \"@");
      } else if (fractions) {
        iface(XCellRangeData.class, range).setDataArray(new Object[][] {
          {1.33, "One digit"},
          {-0.25, "Two digits"},
          {3.14159, "Three digits"},
          {-1.25, "Sixteenths"},
          {0.98, "Rounded whole number"},
        });
        setFormat(formats, locale, sheet, "A1", "# ?/?");
        setFormat(formats, locale, sheet, "A2", "# ??/??");
        setFormat(formats, locale, sheet, "A3", "# ???/???");
        setFormat(formats, locale, sheet, "A4:A5", "# ?/16");
      } else if (thresholds) {
        iface(XCellRangeData.class, range).setDataArray(new Object[][] {
          {999.999, "Below threshold"},
          {1000.0, "Thousands"},
          {999999.999, "Rounds up within thousands"},
          {1000000.0, "Millions"},
          {-1250.25, "Negative amount"},
        });
        setFormat(formats, locale, sheet, "A1:A4", "[>=1000000]0.0,,\" M\";[>=1000]0.0,\" K\";0.00");
        setFormat(formats, locale, sheet, "A5", "[<0]($#,##0.00);$#,##0.00");
      } else {
        iface(XCellRangeData.class, range).setDataArray(new Object[][] {
          {"Region & stock", "", "Units"},
          {"North", "Desk", 5.0},
          {"", "Lamp", 8.0},
          {"007", "=2+3", -0.125},
          {"'literal", "line one\nline two", 1220.0},
        });
        iface(XMergeable.class, sheet.getCellRangeByName("A1:B1")).merge(true);
        iface(XMergeable.class, sheet.getCellRangeByName("A2:A3")).merge(true);
        setFormat(formats, locale, sheet, "C4", "0.0%");
        setFormat(formats, locale, sheet, "C5", "0.0E+00");
      }
      if (!iface(XSelectionSupplier.class, view).select(range))
        throw new IllegalStateException("Calc did not select the fixture");
      var data = iface(XTransferableSupplier.class, view).getTransferable();
      byte[] htmlBytes = null;
      String textValue = null;
      for (var flavor : data.getTransferDataFlavors()) {
        if (flavor.MimeType.equals("text/html")) htmlBytes = (byte[]) data.getTransferData(flavor);
        if (flavor.MimeType.equals("text/plain;charset=utf-16"))
          textValue = (String) data.getTransferData(flavor);
      }
      if (htmlBytes == null || textValue == null)
        throw new IllegalStateException("Calc did not offer HTML and text clipboard flavors");
      Files.write(html, htmlBytes, StandardOpenOption.CREATE_NEW);
      Files.writeString(text, textValue, StandardOpenOption.CREATE_NEW);
    } finally {
      iface(XDesktop.class, desktop).terminate();
    }
  }

  private static void setFormat(com.sun.star.util.XNumberFormats formats, Locale locale,
      XSpreadsheet sheet, String cell, String code) throws Exception {
    int key = formats.queryKey(code, locale, true);
    if (key == -1) key = formats.addNew(code, locale);
    iface(XPropertySet.class, sheet.getCellRangeByName(cell)).setPropertyValue("NumberFormat", key);
  }

  private static void writeReadback(Object document, XSpreadsheet sheet, Path report)
      throws Exception {
    var formats = iface(XNumberFormatsSupplier.class, document).getNumberFormats();
    var output = new StringBuilder("address\ttype\tvalue\tformat\n");
    for (int row = 0; row < 5; row++) {
      for (int column = 0; column < 3; column++) {
        var cell = sheet.getCellByPosition(column, row);
        var type = cell.getType();
        var address = String.valueOf((char) ('A' + column)) + (row + 1);
        var key = (Integer) iface(XPropertySet.class, cell).getPropertyValue("NumberFormat");
        var format = formats.getByKey(key).getPropertyValue("FormatString");
        var value = type == CellContentType.VALUE ? Double.toString(cell.getValue())
            : type == CellContentType.FORMULA ? cell.getFormula()
            : iface(XTextRange.class, cell).getString();
        var encoded = Base64.getEncoder().encodeToString(value.getBytes(StandardCharsets.UTF_8));
        output.append(address).append('\t').append(type.getValue()).append('\t')
            .append(encoded).append('\t').append(format).append('\n');
      }
    }
    for (var address : new String[] {"A1", "A2"}) {
      var cursor = sheet.createCursorByRange(iface(XSheetCellRange.class, sheet.getCellRangeByName(address)));
      cursor.collapseToMergedArea();
      var range = iface(XCellRangeAddressable.class, cursor).getRangeAddress();
      output.append(address).append("\tmerge\t").append(range.StartRow).append(',')
          .append(range.EndRow + 1).append(',').append(range.StartColumn).append(',')
          .append(range.EndColumn + 1).append('\n');
    }
    Files.writeString(report, output, StandardOpenOption.CREATE_NEW);
  }

  private static class Html extends WeakBase implements XTransferable {
    private final DataFlavor flavor = new DataFlavor(
        "application/x-openoffice-html-simple;windows_formatname=\"HTML Format\"",
        "HTML Format", new Type(byte[].class));
    private final byte[] bytes;

    Html(String fragment) {
      // Calc's HTML Format transfer uses CF_HTML byte offsets and no import dialog.
      var prefix = "<html><head><meta charset=\"utf-8\"></head><body><!--StartFragment-->";
      var suffix = "<!--EndFragment--></body></html>";
      var header = "Version:1.0\r\nStartHTML:%010d\r\nEndHTML:%010d\r\n"
          + "StartFragment:%010d\r\nEndFragment:%010d\r\n";
      int start = String.format(java.util.Locale.ROOT, header, 0, 0, 0, 0).length();
      int fragmentStart = start + prefix.length();
      int fragmentEnd = fragmentStart + fragment.getBytes(StandardCharsets.UTF_8).length;
      var offsets = String.format(java.util.Locale.ROOT, header, start,
          fragmentEnd + suffix.length(), fragmentStart, fragmentEnd);
      bytes = (offsets + prefix + fragment + suffix).getBytes(StandardCharsets.UTF_8);
    }

    public DataFlavor[] getTransferDataFlavors() {
      return new DataFlavor[] {flavor};
    }

    public boolean isDataFlavorSupported(DataFlavor wanted) {
      return flavor.MimeType.equals(wanted.MimeType);
    }

    public Object getTransferData(DataFlavor wanted) throws UnsupportedFlavorException {
      if (!isDataFlavorSupported(wanted)) throw new UnsupportedFlavorException();
      return bytes;
    }
  }
}
