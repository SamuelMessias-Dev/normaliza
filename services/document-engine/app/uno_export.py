"""Run under the Python interpreter that ships with the system UNO bindings."""
import sys
import time

import uno


def prop(name, value):
    result = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    result.Name = name
    result.Value = value
    return result


def main(pipe, source, target, font="", size="12"):
    context = uno.getComponentContext()
    resolver = context.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", context)
    for attempt in range(100):
        try:
            remote = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            break
        except Exception:
            if attempt == 99:
                raise
            time.sleep(0.15)
    desktop = remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
    document = desktop.loadComponentFromURL(uno.systemPathToFileUrl(source), "_blank", 0, (
        prop("Hidden", True), prop("ReadOnly", True), prop("MacroExecutionMode", 0),
        prop("UpdateDocMode", 0)
    ))
    if document is None:
        raise RuntimeError("Writer could not open the document")
    if font:
        styles = document.getStyleFamilies().getByName("ParagraphStyles")
        for index in range(1, 10):
            for name in (f"Contents {index}", f"TOC {index}"):
                if styles.hasByName(name):
                    style = styles.getByName(name)
                    style.CharFontName = font
                    style.CharHeight = float(size)
                    style.CharColor = 0
    indexes = document.getDocumentIndexes()
    count = indexes.getCount()
    previous = None
    for _ in range(5):
        for index in range(count):
            indexes.getByIndex(index).update()
        document.refresh()
        current = tuple(indexes.getByIndex(index).getAnchor().getString() for index in range(count))
        if current == previous:
            break
        previous = current
    else:
        raise RuntimeError("Writer index pagination did not stabilize")
    document.storeToURL(uno.systemPathToFileUrl(target), (
        prop("FilterName", "writer_pdf_Export"), prop("Overwrite", True),
    ))
    document.close(True)
    desktop.terminate()
    print(count)


if __name__ == "__main__":
    main(*sys.argv[1:])
