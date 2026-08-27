import org.junit.platform.launcher.*;
import org.junit.platform.launcher.core.*;
import org.junit.platform.launcher.listeners.*;
import static org.junit.platform.engine.discovery.DiscoverySelectors.*;

public class RunTests {
    public static void main(String[] args) {
        LauncherDiscoveryRequestBuilder b = LauncherDiscoveryRequestBuilder.request();
        if (args.length == 0) {
            b.selectors(selectPackage("com.docxmerger.cases"));
        } else {
            for (String c : args) b.selectors(selectClass(c));
        }
        LauncherDiscoveryRequest request = b.build();
        Launcher launcher = LauncherFactory.create();
        SummaryGeneratingListener listener = new SummaryGeneratingListener();
        launcher.registerTestExecutionListeners(listener);
        launcher.execute(request);
        java.io.PrintWriter pw = new java.io.PrintWriter(System.out);
        listener.getSummary().printTo(pw);
        listener.getSummary().printFailuresTo(pw, 20);
        pw.flush();
        if (listener.getSummary().getTotalFailureCount() > 0) System.exit(1);
    }
}
