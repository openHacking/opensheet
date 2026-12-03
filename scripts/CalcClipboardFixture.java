import com.sun.star.beans.PropertyValue;
import com.sun.star.beans.XPropertySet;
import com.sun.star.bridge.UnoUrlResolver;
import com.sun.star.comp.helper.Bootstrap;
import com.sun.star.connection.NoConnectException;
import com.sun.star.datatransfer.XTransferableSupplier;
import com.sun.star.frame.XComponentLoader;
import com.sun.star.frame.XDesktop;
import com.sun.star.frame.XModel;
import com.sun.star.lang.Locale;
import com.sun.star.sheet.XCellRangeData;
import com.sun.star.sheet.XSpreadsheet;
import com.sun.star.sheet.XSpreadsheetDocument;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;
import com.sun.star.util.XMergeable;
import com.sun.star.util.XNumberFormatsSupplier;
import com.sun.star.view.XSelectionSupplier;
import java.net.InetAddress;
import java.net.ServerSocket;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.util.Comparator;
import java.util.concurrent.TimeUnit;

/** Capture Calc's clipboard flavors without changing the desktop clipboard. */
class CalcClipboardFixture {
  private static <T> T iface(Class<T> type, Object object) {
    T result = UnoRuntime.queryInterface(type, object);
    if (result == null) throw new IllegalStateException("Missing UNO interface " + type.getName());
    return result;
  }

  public static void main(String[] args) throws Exception {
    if (args.length != 2)
      throw new IllegalArgumentException("Pass the soffice executable and a new output prefix");
    var html = Path.of(args[1] + ".html");
    var text = Path.of(args[1] + ".tsv");
    if (Files.exists(html) || Files.exists(text))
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
        capture(process, address, html, text);
      } finally {
        if (!process.waitFor(5, TimeUnit.SECONDS)) process.destroyForcibly().waitFor();
      }
    } finally {
      try (var paths = Files.walk(temporary)) {
        for (var path : paths.sorted(Comparator.reverseOrder()).toList()) Files.delete(path);
      }
    }
  }

  private static void capture(Process process, String address, Path html, Path text)
      throws Exception {
    var resolver = UnoUrlResolver.create(Bootstrap.createInitialComponentContext(null));
    XComponentContext remote = null;
    for (int attempt = 0; attempt < 50 && process.isAlive(); attempt++) {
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
      var range = sheet.getCellRangeByName("A1:C5");
      iface(XCellRangeData.class, range).setDataArray(new Object[][] {
        {"Region & stock", "", "Units"},
        {"North", "Desk", 5.0},
        {"", "Lamp", 8.0},
        {"007", "=2+3", -0.125},
        {"'literal", "line one\nline two", 1220.0},
      });
      iface(XMergeable.class, sheet.getCellRangeByName("A1:B1")).merge(true);
      iface(XMergeable.class, sheet.getCellRangeByName("A2:A3")).merge(true);
      var formats = iface(XNumberFormatsSupplier.class, document).getNumberFormats();
      var locale = new Locale("en", "US", "");
      setFormat(formats, locale, sheet, "C4", "0.0%");
      setFormat(formats, locale, sheet, "C5", "0.0E+00");
      var view = iface(XModel.class, document).getCurrentController();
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
}
