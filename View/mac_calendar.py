"""Системный AppKit-календарь с отдельным циклом обработки событий."""

from datetime import date
import os
import sys

import AppKit as ak


class Anchor(ak.NSWindow):
    def canBecomeKeyWindow(self):
        return True


class CalendarActions(ak.NSObject):
    def choose_(self, sender):
        self.finish_(self.formatter.stringFromDate_(sender.dateValue()))

    def clear_(self, sender):
        self.finish_("clear")

    def applicationDidResignActive_(self, notification):
        self.finish_("cancel")

    def popoverDidClose_(self, notification):
        self.finish_("cancel")

    def finish_(self, value):
        print(value, flush=True)
        os._exit(0)


def run(initial, left, top, width, button_height, can_clear):
    app = ak.NSApplication.sharedApplication()
    app.setActivationPolicy_(ak.NSApplicationActivationPolicyAccessory)
    app.finishLaunching()
    actions = CalendarActions.alloc().init()
    app.setDelegate_(actions)
    actions.formatter = ak.NSDateFormatter.alloc().init()
    actions.formatter.setLocale_(ak.NSLocale.localeWithLocaleIdentifier_("en_US_POSIX"))
    actions.formatter.setDateFormat_("yyyy-MM-dd")

    picker = ak.NSDatePicker.alloc().initWithFrame_(ak.NSMakeRect(0, 0, 220, 180))
    picker.setDatePickerStyle_(ak.NSDatePickerStyleClockAndCalendar)
    picker.setDatePickerElements_(ak.NSDatePickerElementFlagYearMonthDay)
    picker.setDateValue_(actions.formatter.dateFromString_(initial))
    picker.setTarget_(actions)
    picker.setAction_("choose:")
    picker.sizeToFit()

    size = picker.frame().size
    bottom = 34 if can_clear else 8
    popup_width, popup_height = size.width + 16, size.height + bottom + 8
    view = ak.NSView.alloc().initWithFrame_(ak.NSMakeRect(0, 0, popup_width, popup_height))
    picker.setFrameOrigin_(ak.NSMakePoint(8, bottom))
    view.addSubview_(picker)
    if can_clear:
        clear = ak.NSButton.buttonWithTitle_target_action_("Очистить дату", actions, "clear:")
        clear.sizeToFit()
        clear.setFrameOrigin_(ak.NSMakePoint((popup_width - clear.frame().size.width) / 2, 4))
        view.addSubview_(clear)

    controller = ak.NSViewController.alloc().init()
    controller.setView_(view)
    popup = ak.NSPopover.alloc().init()
    popup.setDelegate_(actions)
    popup.setContentViewController_(controller)
    popup.setContentSize_(ak.NSMakeSize(popup_width, popup_height))
    popup.setBehavior_(ak.NSPopoverBehaviorTransient)

    screen_top = ak.NSScreen.screens()[0].frame().size.height
    rect = ak.NSMakeRect(left, screen_top - top - button_height, width, button_height)
    anchor = Anchor.alloc().initWithContentRect_styleMask_backing_defer_(
        rect, ak.NSWindowStyleMaskBorderless, ak.NSBackingStoreBuffered, False)
    anchor.setOpaque_(False)
    anchor.setBackgroundColor_(ak.NSColor.clearColor())
    anchor.setIgnoresMouseEvents_(True)
    app.activateIgnoringOtherApps_(True)
    anchor.makeKeyAndOrderFront_(None)
    popup.showRelativeToRect_ofView_preferredEdge_(anchor.contentView().bounds(),
                                                  anchor.contentView(), ak.NSMinYEdge)
    view.window().makeKeyWindow()
    view.window().makeFirstResponder_(picker)

    def escape(event):
        if event.keyCode() == 53:
            actions.finish_("cancel")
        return event

    monitor = ak.NSEvent.addLocalMonitorForEventsMatchingMask_handler_(ak.NSEventMaskKeyDown, escape)
    app.run()
    ak.NSEvent.removeMonitor_(monitor)


if __name__ == "__main__":
    initial, left, top, width, height, clear = sys.argv[1:]
    run(initial, int(left), int(top), int(width), int(height), clear == "1")
