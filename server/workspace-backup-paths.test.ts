import { describe, expect, it } from "vitest";
import { movedHome, restoreWorkspacePaths } from "./workspace-backup-paths.ts";

// Rebased paths are joined with the platform's separator, so on Windows they come back with backslashes.
const slashes = (value: unknown) => JSON.parse(JSON.stringify(value).replaceAll("\\\\", "/"));

describe("restoreWorkspacePaths", () => {
  it("moves working folders in the old Mac home folder to the new one", () => {
    const paths = restoreWorkspacePaths("/Examples/old/.openmausbot", "/Examples/new/.openmausbot");
    const bot = { id: "bot", cwd: "/Examples/old/maus/site", tasks: [
      { threadId: "t", cwd: "/Examples/old/maus/site", resumeCursors: { claude: "kept" } },
      { threadId: "w", cwd: "/Examples/old/.openmausbot/task-workspaces/bot/w" },
    ] };
    paths.definitions(bot, "bot");
    expect(slashes(bot)).toEqual({ id: "bot", cwd: "/Examples/new/maus/site", tasks: [
      { threadId: "t", cwd: "/Examples/new/maus/site", resumeCursors: { claude: "kept" } },
      { threadId: "w", cwd: "/Examples/new/.openmausbot/task-workspaces/bot/w" },
    ] });
    expect(paths.text("Work in /Examples/old/maus/site and /Examples/old/.openmausbot/files. Not /Examples/older/x."))
      .toBe("Work in /Examples/new/maus/site and /Examples/new/.openmausbot/files. Not /Examples/older/x.");
    const message = { text: "hi", attachments: [{ path: "/Examples/old/Desktop/a.png" }] };
    paths.message(message);
    expect(slashes(message.attachments[0]!.path)).toBe("/Examples/new/Desktop/a.png");
    expect(paths.leftBehind()).toBeNull();
  });

  it("moves a Windows home folder the same way", () => {
    const paths = restoreWorkspacePaths("C:\\example\\Old\\.openmausbot", "D:\\example\\New\\.openmausbot");
    const room = { id: "room", cwd: "c:\\examples\\old\\Projects\\site" };
    paths.definitions(room);
    expect(room.cwd.replaceAll("\\", "/")).toBe("D:/Examples/New/Projects/site");
  });

  it("moves paths between Linux home folders whose names differ only by case", () => {
    const paths = restoreWorkspacePaths("/home/Ada/.openmausbot", "/home/ada/.openmausbot");
    const bot = { cwd: "/home/Ada/projects/site", tasks: [{ cwd: "/home/Ada/.openmausbot/workspaces/task" }] };
    const message = { text: "A file", attachments: [{ path: "/home/Ada/Documents/notes.txt" }] };
    paths.definitions(bot, "bot");
    paths.message(message);
    expect(slashes(bot)).toEqual({ cwd: "/home/ada/projects/site", tasks: [{ cwd: "/home/ada/.openmausbot/workspaces/task" }] });
    expect(slashes(message.attachments[0]!.path)).toBe("/home/ada/Documents/notes.txt");
    expect(paths.text("Work in /home/Ada/projects/site. Keep /home/ADAM/projects."))
      .toBe("Work in /home/ada/projects/site. Keep /home/ADAM/projects.");
  });

  it("matches a Windows home folder whatever the case of Examples", () => {
    expect(movedHome("C:\\example\\Old\\.openmausbot", "D:\\example\\New\\.openmausbot")).toEqual(["C:\\example\\Old", "D:\\example\\New"]);
  });

  it("moves a working folder whose name Windows reserves, like con, between Macs", () => {
    const bot = { cwd: "/Examples/old/con/site" };
    const paths = restoreWorkspacePaths("/Examples/old/.openmausbot", "/Examples/new/.openmausbot");
    paths.definitions(bot, "bot");
    expect(slashes(bot.cwd)).toBe("/Examples/new/con/site");
    expect(paths.text("See /Examples/old/con/site")).toBe("See /Examples/new/con/site");
    const escape = { cwd: "/Examples/old/../root/site" };
    paths.definitions(escape, "bot");
    expect(escape.cwd).toBe("/Examples/old/../root/site");
  });

  it("leaves paths outside the home folder as they are", () => {
    const room = { cwd: "/Volumes/work/site" };
    restoreWorkspacePaths("/Examples/old/.openmausbot", "/Examples/new/.openmausbot").definitions(room);
    expect(room.cwd).toBe("/Volumes/work/site");
  });

  it("moves nothing for the same home, a Cloud home, another kind of computer or a data folder set elsewhere", () => {
    expect(movedHome("/Examples/ada/.openmausbot", "/Examples/ada/.openmausbot")).toBeNull();
    expect(movedHome("/Examples/ada/.openmausbot", "/Examples/Ada/.openmausbot")).toBeNull();
    expect(movedHome("/Examples/ada/.openmausbot", "/var/lib/openmausbot/ada/.openmausbot")).toBeNull();
    expect(movedHome("/Examples/ada/.openmausbot", "/home/ada/.openmausbot")).toBeNull();
    expect(movedHome("C:\\example\\Ada\\.openmausbot", "/example/ada/.openmausbot")).toBeNull();
    expect(movedHome("/Examples/ada/data", "/Examples/bo/data")).toBeNull();
    expect(movedHome("/home/ada/.openmausbot", "/home/bo/.openmausbot")).toEqual(["/home/ada", "/home/bo"]);
    const bot = { cwd: "/Examples/ada/site" };
    restoreWorkspacePaths("/Examples/ada/.openmausbot", "/var/lib/openmausbot/ada/.openmausbot").definitions(bot);
    expect(bot.cwd).toBe("/Examples/ada/site");
  });
});
