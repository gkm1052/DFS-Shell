function onOpen() {
  SpreadsheetApp.getUi().createMenu('DFS-Shell')
    .addItem('Open', 'showTerminal')
    .addToUi();
}

function showTerminal() {
  var html = HtmlService.createHtmlOutputFromFile('Terminal')
    .setTitle('DFS-Shell')
    .setWidth(500);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getRootFolder() {
  var props = PropertiesService.getDocumentProperties();
  var rootId = props.getProperty('ROOT_FOLDER_ID');
  if (!rootId) {
    var root = DriveApp.createFolder('SpreadsheetFS');
    rootId = root.getId();
    props.setProperty('ROOT_FOLDER_ID', rootId);
  }
  return DriveApp.getFolderById(rootId);
}

function getCurrentFolder() {
  var props = PropertiesService.getUserProperties();
  var currId = props.getProperty('CURRENT_FOLDER_ID');
  if (!currId) {
    var root = getRootFolder();
    currId = root.getId();
    props.setProperty('CURRENT_FOLDER_ID', currId);
  }
  return DriveApp.getFolderById(currId);
}

function setCurrentFolder(folder) {
  PropertiesService.getUserProperties().setProperty('CURRENT_FOLDER_ID', folder.getId());
}

function resolvePath(path, baseFolder = getCurrentFolder(), returnFile = false) {
  if (!path) return baseFolder;
  path = path.replace(/^~/, '/');
  var parts = path.split('/').filter(p => p !== '');
  var current = path.startsWith('/') ? getRootFolder() : baseFolder;
  for (var i = 0; i < parts.length; i++) {
    var part = parts[i];
    if (part === '.') continue;
    if (part === '..') {
      var parents = current.getParents();
      if (parents.hasNext()) current = parents.next();
      continue;
    }
    var isLast = (i === parts.length - 1);
    if (returnFile && isLast) {
      var files = current.getFilesByName(part);
      if (files.hasNext()) {
        var file = files.next();
        var desc = file.getDescription() || '';
        if (desc.startsWith('SYMLINK:')) {
          return resolvePath(desc.substring(8), getRootFolder(), returnFile);
        }
        return file;
      }
      throw 'No such file: ' + part;
    } else {
      var folders = current.getFoldersByName(part);
      if (folders.hasNext()) {
        current = folders.next();
      } else if (isLast) {
        throw 'No such directory: ' + part;
      } else {
        throw 'Path not found: ' + part;
      }
    }
  }
  return current;
}

function createFoldersAlongPath(path) {
  var parts = path.split('/').filter(p => p !== '');
  var current = path.startsWith('/') ? getRootFolder() : getCurrentFolder();
  for (var part of parts) {
    if (part === '..') {
      var parents = current.getParents();
      if (parents.hasNext()) current = parents.next();
      continue;
    }
    if (part === '.') continue;
    var folders = current.getFoldersByName(part);
    if (!folders.hasNext()) {
      current = current.createFolder(part);
    } else {
      current = folders.next();
    }
  }
  return current;
}

function getRelativePath(folder) {
  var root = getRootFolder();
  var path = [];
  var current = folder;
  while (current.getId() !== root.getId()) {
    path.unshift(current.getName());
    var parents = current.getParents();
    if (!parents.hasNext()) return '/';
    current = parents.next();
  }
  return '/' + path.join('/');
}

function formatItem(item, detailed = false) {
  var type = item.getMimeType() ? (item.getDescription()?.startsWith('SYMLINK:') ? 'link' : 'file') : 'dir';
  if (!detailed) return type + ': ' + item.getName();
  var perms = item.getDescription()?.match(/PERMS:(\d+)/)?.[1] || '644';
  var owner = item.getDescription()?.match(/OWNER:(\S+)/)?.[1] || 'user';
  var size = item.getSize();
  var date = item.getLastUpdated().toISOString().split('T')[0];
  var link = type === 'link' ? ' -> ' + item.getDescription().substring(8) : '';
  return `${type} ${perms} ${owner} ${size} ${date} ${item.getName()}${link}`;
}

function searchFiles(folder, pattern, results = []) {
  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (file.getName().match(new RegExp(pattern.replace('*', '.*')))) {
      results.push(getRelativePath(folder) + '/' + file.getName());
    }
  }
  var folders = folder.getFolders();
  while (folders.hasNext()) {
    searchFiles(folders.next(), pattern, results);
  }
  return results;
}

function buildTree(folder, indent = '', prefix = '') {
  var lines = [];
  var folders = folder.getFolders();
  var files = folder.getFiles();
  var items = [];
  while (folders.hasNext()) items.push({ type: 'dir', item: folders.next() });
  while (files.hasNext()) items.push({ type: 'file', item: files.next() });
  items.sort((a, b) => a.item.getName().localeCompare(b.item.getName()));
  for (var i = 0; i < items.length; i++) {
    var item = items[i].item;
    var isLast = i === items.length - 1;
    lines.push(`${indent}${isLast ? '└──' : '├──'} ${item.getName()}`);
    if (items[i].type === 'dir') {
      lines.push(...buildTree(item, indent + (isLast ? '   ' : '│  ')));
    }
  }
  return lines;
}

function dumpFolder(folder) {
  var data = { name: folder.getName(), type: 'dir', children: [] };
  var folders = folder.getFolders();
  var files = folder.getFiles();
  while (folders.hasNext()) {
    data.children.push(dumpFolder(folders.next()));
  }
  while (files.hasNext()) {
    var file = files.next();
    var fileData = {
      name: file.getName(),
      type: file.getDescription()?.startsWith('SYMLINK:') ? 'link' : 'file',
      size: file.getSize(),
      modified: file.getLastUpdated().toISOString(),
      perms: file.getDescription()?.match(/PERMS:(\d+)/)?.[1] || '644',
      owner: file.getDescription()?.match(/OWNER:(\S+)/)?.[1] || 'user'
    };
    if (fileData.type === 'link') {
      fileData.target = file.getDescription().substring(8);
    } else if (file.getMimeType().startsWith('text/') && file.getSize() < 10 * 1024 * 1024) {
      fileData.content = Utilities.base64Encode(file.getBlob().getDataAsString());
    }
    data.children.push(fileData);
  }
  return data;
}

function addToHistory(cmd) {
  var props = PropertiesService.getUserProperties();
  var history = JSON.parse(props.getProperty('COMMAND_HISTORY') || '[]');
  history.push(cmd);
  if (history.length > 100) history.shift();
  props.setProperty('COMMAND_HISTORY', JSON.stringify(history));
}

function processCommand(cmd) {
  addToHistory(cmd);
  var parts = cmd.trim().split(/\s+/);
  var command = parts[0];
  var args = parts.slice(1);
  try {
    if (command === 'pwd') {
      return getRelativePath(getCurrentFolder());
    } else if (command === 'ls') {
      var detailed = args[0] === '-l';
      var path = detailed ? args[1] : args[0];
      var target = path ? resolvePath(path) : getCurrentFolder();
      var folders = target.getFolders();
      var files = target.getFiles();
      var list = [];
      while (folders.hasNext()) list.push(formatItem(folders.next(), detailed));
      while (files.hasNext()) list.push(formatItem(files.next(), detailed));
      return list.sort().join('\n') || 'Empty directory';
    } else if (command === 'cd') {
      var target = resolvePath(args[0] || '/');
      setCurrentFolder(target);
      return getRelativePath(target);
    } else if (command === 'mkdir') {
      var recursive = args[0] === '-p';
      var path = recursive ? args[1] : args[0];
      if (recursive) {
        createFoldersAlongPath(path);
      } else {
        var parentPath = path.substring(0, path.lastIndexOf('/'));
        var name = path.substring(path.lastIndexOf('/') + 1) || path;
        var parent = parentPath ? resolvePath(parentPath) : getCurrentFolder();
        parent.createFolder(name);
      }
      return 'Created directory';
    } else if (command === 'rmdir') {
      var target = resolvePath(args[0]);
      target.setTrashed(true);
      return 'Removed directory';
    } else if (command === 'touch') {
      var path = args[0];
      var parentPath = path.substring(0, path.lastIndexOf('/'));
      var name = path.substring(path.lastIndexOf('/') + 1) || path;
      var parent = parentPath ? resolvePath(parentPath) : getCurrentFolder();
      parent.createFile(name, '');
      return 'Created file';
    } else if (command === 'rm') {
      var recursive = args[0] === '-r';
      var path = recursive ? args[1] : args[0];
      var target = resolvePath(path, undefined, true) || resolvePath(path);
      if (recursive && !target.getMimeType()) {
        var files = target.getFiles();
        while (files.hasNext()) files.next().setTrashed(true);
        var folders = target.getFolders();
        while (folders.hasNext()) processCommand('rm -r ' + folders.next().getName());
      }
      target.setTrashed(true);
      return 'Removed';
    } else if (command === 'cat') {
      var file = resolvePath(args[0], undefined, true);
      if (file.getMimeType().startsWith('text/')) {
        return file.getBlob().getDataAsString();
      }
      return 'Not a text file';
    } else if (command === 'mv') {
      var source = resolvePath(args[0], undefined, true) || resolvePath(args[0]);
      var destPath = args[1];
      var destParentPath = destPath.substring(0, destPath.lastIndexOf('/'));
      var destName = destPath.substring(destPath.lastIndexOf('/') + 1) || destPath;
      var destParent = destParentPath ? resolvePath(destParentPath) : getCurrentFolder();
      source.moveTo(destParent);
      if (destName !== source.getName()) source.setName(destName);
      return 'Moved';
    } else if (command === 'cp') {
      var recursive = args[0] === '-r';
      var sourcePath = recursive ? args[1] : args[0];
      var destPath = recursive ? args[2] : args[1];
      var source = resolvePath(sourcePath, undefined, true) || resolvePath(sourcePath);
      var destParent = destPath.endsWith('/') ? resolvePath(destPath) : resolvePath(destPath.substring(0, destPath.lastIndexOf('/')) || '.', getCurrentFolder());
      if (source.getMimeType()) {
        source.makeCopy(source.getName(), destParent);
      } else {
        var newDir = destParent.createFolder(source.getName());
        var files = source.getFiles();
        while (files.hasNext()) files.next().makeCopy(files.next().getName(), newDir);
        var folders = source.getFolders();
        while (folders.hasNext()) {
          var sub = folders.next();
          processCommand('cp -r ' + sub.getName() + ' ' + newDir.getName() + '/' + sub.getName());
        }
      }
      return 'Copied';
    } else if (command === 'download') {
      var file = resolvePath(args[0], undefined, true);
      return file.getDownloadUrl();
    } else if (command === 'upload') {
      return 'Select file to upload to ' + getRelativePath(getCurrentFolder());
    } else if (command === 'find') {
      var path = args[0];
      var pattern = args[1] || '*';
      var target = resolvePath(path);
      var results = searchFiles(target, pattern);
      return results.join('\n') || 'No matches found';
    } else if (command === 'grep') {
      var pattern = args[0];
      var file = resolvePath(args[1], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = file.getBlob().getDataAsString();
      var lines = content.split('\n').filter(line => line.match(new RegExp(pattern)));
      return lines.join('\n') || 'No matches found';
    } else if (command === 'ln') {
      if (args[0] !== '-s') return 'Use ln -s target linkname';
      var targetPath = args[1];
      var linkPath = args[2];
      var linkParentPath = linkPath.substring(0, linkPath.lastIndexOf('/'));
      var linkName = linkPath.substring(linkPath.lastIndexOf('/') + 1) || linkPath;
      var linkParent = linkParentPath ? resolvePath(linkParentPath) : getCurrentFolder();
      var linkFile = linkParent.createFile(linkName, '');
      linkFile.setDescription('SYMLINK:' + targetPath);
      return 'Created symlink';
    } else if (command === 'chmod') {
      var path = args[0];
      var mode = args[1];
      if (!mode.match(/^\d{3}$/)) return 'Invalid mode (use 644, 755, etc.)';
      var target = resolvePath(path, undefined, true) || resolvePath(path);
      var desc = target.getDescription() || '';
      desc = desc.replace(/PERMS:\d+/, '') + 'PERMS:' + mode;
      target.setDescription(desc);
      return 'Permissions set';
    } else if (command === 'chown') {
      var path = args[0];
      var owner = args[1];
      var target = resolvePath(path, undefined, true) || resolvePath(path);
      var desc = target.getDescription() || '';
      desc = desc.replace(/OWNER:\S+/, '') + 'OWNER:' + owner;
      target.setDescription(desc);
      return 'Owner set';
    } else if (command === 'tree') {
      var target = args[0] ? resolvePath(args[0]) : getCurrentFolder();
      var lines = buildTree(target);
      return lines.join('\n') || 'Empty directory';
    } else if (command === 'dump') {
      var root = getRootFolder();
      var data = dumpFolder(root);
      var blob = Utilities.newBlob(JSON.stringify(data, null, 2), 'application/json', 'filesystem_dump.json');
      var file = getRootFolder().createFile(blob);
      return file.getDownloadUrl();
    } else if (command === 'append') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = args.slice(1).join(' ');
      var current = file.getBlob().getDataAsString();
      file.setContent(current + '\n' + content);
      return 'Appended to ' + args[0];
    } else if (command === 'edit') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = args.slice(1).join(' ');
      file.setContent(content);
      return 'Edited ' + args[0];
    } else if (command === 'head') {
      var file = resolvePath(args[0], undefined, true);
      var n = parseInt(args[1] || 10);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var lines = file.getBlob().getDataAsString().split('\n').slice(0, n);
      return lines.join('\n');
    } else if (command === 'tail') {
      var file = resolvePath(args[0], undefined, true);
      var n = parseInt(args[1] || 10);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var lines = file.getBlob().getDataAsString().split('\n');
      return lines.slice(-n).join('\n');
    } else if (command === 'wc') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = file.getBlob().getDataAsString();
      var lines = content.split('\n').length;
      var words = content.split(/\s+/).length;
      var chars = content.length;
      return `${lines} lines, ${words} words, ${chars} chars`;
    } else if (command === 'compress') {
      var target = resolvePath(args[0], undefined, true) || resolvePath(args[0]);
      var zip = Utilities.zip(target.getMimeType() ? [target.getBlob()] : target.getFiles().map(f => f.getBlob()), target.getName() + '.zip');
      var parent = getCurrentFolder();
      parent.createFile(zip);
      return 'Compressed to ' + target.getName() + '.zip';
    } else if (command === 'extract') {
      var zip = resolvePath(args[0], undefined, true);
      var dest = resolvePath(args[1]);
      var blobs = Utilities.unzip(zip.getBlob());
      blobs.forEach(blob => dest.createFile(blob));
      return 'Extracted to ' + args[1];
    } else if (command === 'truncate') {
      var file = resolvePath(args[0], undefined, true);
      var size = parseInt(args[1]);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = file.getBlob().getDataAsString().substring(0, size);
      file.setContent(content);
      return 'Truncated to ' + size + ' bytes';
    } else if (command === 'stat') {
      var target = resolvePath(args[0], undefined, true) || resolvePath(args[0]);
      var desc = target.getDescription() || '';
      var perms = desc.match(/PERMS:(\d+)/)?.[1] || '644';
      var owner = desc.match(/OWNER:(\S+)/)?.[1] || 'user';
      var type = target.getMimeType() ? (desc.startsWith('SYMLINK:') ? 'link' : 'file') : 'dir';
      return `Name: ${target.getName()}\nType: ${type}\nSize: ${target.getSize()}\nModified: ${target.getLastUpdated()}\nPerms: ${perms}\nOwner: ${owner}\nMime: ${target.getMimeType() || 'directory'}`;
    } else if (command === 'type') {
      var file = resolvePath(args[0], undefined, true);
      return file.getMimeType();
    } else if (command === 'hash') {
      var file = resolvePath(args[0], undefined, true);
      var content = file.getBlob().getDataAsString();
      return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, content).map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
    } else if (command === 'link') {
      var file = resolvePath(args[0], undefined, true);
      var targetPath = args[1];
      var parentPath = targetPath.substring(0, targetPath.lastIndexOf('/'));
      var name = targetPath.substring(targetPath.lastIndexOf('/') + 1) || targetPath;
      var parent = parentPath ? resolvePath(parentPath) : getCurrentFolder();
      file.makeCopy(name, parent);
      return 'Created hard link';
    } else if (command === 'readlink') {
      var file = resolvePath(args[0], undefined, true);
      var desc = file.getDescription() || '';
      if (!desc.startsWith('SYMLINK:')) return 'Not a symlink';
      return desc.substring(8);
    } else if (command === 'split') {
      var file = resolvePath(args[0], undefined, true);
      var size = parseInt(args[1]);
      var content = file.getBlob().getDataAsString();
      var parent = getCurrentFolder();
      for (var i = 0; i < content.length; i += size) {
        parent.createFile(file.getName() + '.part' + i, content.substring(i, i + size));
      }
      return 'Split into parts';
    } else if (command === 'join') {
      var prefix = args[0];
      var dest = resolvePath(args[1], undefined, true);
      var parent = getCurrentFolder();
      var files = parent.getFiles();
      var content = '';
      while (files.hasNext()) {
        var f = files.next();
        if (f.getName().startsWith(prefix)) content += f.getBlob().getDataAsString();
      }
      dest.setContent(content);
      return 'Joined parts';
    } else if (command === 'du') {
      var target = args[0] ? resolvePath(args[0]) : getCurrentFolder();
      var size = 0;
      var files = target.getFiles();
      while (files.hasNext()) size += files.next().getSize();
      var folders = target.getFolders();
      while (folders.hasNext()) size += parseInt(processCommand('du ' + folders.next().getName()).split(' ')[0]);
      return size + ' bytes';
    } else if (command === 'mklink') {
      var dir = resolvePath(args[0]);
      var linkPath = args[1];
      var linkParentPath = linkPath.substring(0, linkPath.lastIndexOf('/'));
      var linkName = linkPath.substring(linkPath.lastIndexOf('/') + 1) || linkPath;
      var linkParent = linkParentPath ? resolvePath(linkParentPath) : getCurrentFolder();
      var linkFile = linkParent.createFile(linkName, '');
      linkFile.setDescription('SYMLINK:' + getRelativePath(dir));
      return 'Created directory symlink';
    } else if (command === 'pushd') {
      var props = PropertiesService.getUserProperties();
      var stack = JSON.parse(props.getProperty('DIR_STACK') || '[]');
      stack.push(getCurrentFolder().getId());
      props.setProperty('DIR_STACK', JSON.stringify(stack));
      var target = resolvePath(args[0]);
      setCurrentFolder(target);
      return getRelativePath(target);
    } else if (command === 'popd') {
      var props = PropertiesService.getUserProperties();
      var stack = JSON.parse(props.getProperty('DIR_STACK') || '[]');
      var id = stack.pop();
      if (!id) return 'Stack empty';
      props.setProperty('DIR_STACK', JSON.stringify(stack));
      var target = DriveApp.getFolderById(id);
      setCurrentFolder(target);
      return getRelativePath(target);
    } else if (command === 'dirs') {
      var props = PropertiesService.getUserProperties();
      var stack = JSON.parse(props.getProperty('DIR_STACK') || '[]');
      return stack.map(id => getRelativePath(DriveApp.getFolderById(id))).join('\n');
    } else if (command === 'sync') {
      return 'Filesystem synced';
    } else if (command === 'rename') {
      var pattern = args[0];
      var repl = args[1];
      var path = resolvePath(args[2]);
      var files = path.getFiles();
      while (files.hasNext()) {
        var file = files.next();
        var newName = file.getName().replace(new RegExp(pattern), repl);
        file.setName(newName);
      }
      return 'Renamed files';
    } else if (command === 'archive') {
      var dir = resolvePath(args[0]);
      var zip = Utilities.zip(dir.getFiles().map(f => f.getBlob()), dir.getName() + '.zip');
      getCurrentFolder().createFile(zip);
      return 'Archived to ' + dir.getName() + '.zip';
    } else if (command === 'cpdir') {
      var source = resolvePath(args[0]);
      var dest = resolvePath(args[1]);
      var newDir = dest.createFolder(source.getName());
      var folders = source.getFolders();
      while (folders.hasNext()) {
        var sub = folders.next();
        processCommand('cpdir ' + sub.getName() + ' ' + newDir.getName() + '/' + sub.getName());
      }
      return 'Copied directory structure';
    } else if (command === 'rmempty') {
      var dir = resolvePath(args[0]);
      var folders = dir.getFolders();
      while (folders.hasNext()) {
        var sub = folders.next();
        if (!sub.getFiles().hasNext() && !sub.getFolders().hasNext()) {
          sub.setTrashed(true);
        }
      }
      return 'Removed empty directories';
    } else if (command === 'locate') {
      var pattern = args[0] || '*';
      var results = searchFiles(getRootFolder(), pattern);
      return results.join('\n') || 'No matches found';
    } else if (command === 'sort') {
      var path = resolvePath(args[0]);
      var field = args[1] || 'name';
      var items = [];
      var folders = path.getFolders();
      var files = path.getFiles();
      while (folders.hasNext()) items.push(folders.next());
      while (files.hasNext()) items.push(files.next());
      items.sort((a, b) => {
        if (field === 'size') return a.getSize() - b.getSize();
        if (field === 'modified') return a.getLastUpdated() - b.getLastUpdated();
        return a.getName().localeCompare(b.getName());
      });
      return items.map(item => formatItem(item)).join('\n');
    } else if (command === 'filter') {
      var path = resolvePath(args[0]);
      var ext = args[1];
      var files = path.getFiles();
      var list = [];
      while (files.hasNext()) {
        var file = files.next();
        if (file.getName().endsWith('.' + ext)) list.push(formatItem(file));
      }
      return list.join('\n') || 'No matches found';
    } else if (command === 'count') {
      var path = resolvePath(args[0]);
      var fileCount = 0, dirCount = 0;
      var files = path.getFiles();
      var folders = path.getFolders();
      while (files.hasNext()) { files.next(); fileCount++; }
      while (folders.hasNext()) { folders.next(); dirCount++; }
      return `Files: ${fileCount}, Dirs: ${dirCount}`;
    } else if (command === 'diff') {
      var file1 = resolvePath(args[0], undefined, true);
      var file2 = resolvePath(args[1], undefined, true);
      if (!file1.getMimeType().startsWith('text/') || !file2.getMimeType().startsWith('text/')) return 'Not text files';
      var lines1 = file1.getBlob().getDataAsString().split('\n');
      var lines2 = file2.getBlob().getDataAsString().split('\n');
      var diff = [];
      for (var i = 0; i < Math.max(lines1.length, lines2.length); i++) {
        if (lines1[i] !== lines2[i]) diff.push(`Line ${i+1}: ${lines1[i] || ''} != ${lines2[i] || ''}`);
      }
      return diff.join('\n') || 'Files are identical';
    } else if (command === 'uniq') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var lines = file.getBlob().getDataAsString().split('\n');
      var unique = [...new Set(lines)];
      file.setContent(unique.join('\n'));
      return 'Removed duplicates';
    } else if (command === 'top') {
      var n = parseInt(args[0] || 10);
      var files = [];
      var search = folder => {
        var fs = folder.getFiles();
        while (fs.hasNext()) files.push(fs.next());
        var folders = folder.getFolders();
        while (folders.hasNext()) search(folders.next());
      };
      search(getRootFolder());
      files.sort((a, b) => b.getSize() - a.getSize());
      return files.slice(0, n).map(f => `${getRelativePath(f.getParents().next())}/${f.getName()} ${f.getSize()} bytes`).join('\n');
    } else if (command === 'stats') {
      var path = args[0] ? resolvePath(args[0]) : getRootFolder();
      var size = 0, fileCount = 0, dirCount = 0;
      var search = folder => {
        var fs = folder.getFiles();
        while (fs.hasNext()) { size += fs.next().getSize(); fileCount++; }
        var folders = folder.getFolders();
        while (folders.hasNext()) { search(folders.next()); dirCount++; }
      };
      search(path);
      return `Total size: ${size} bytes, Files: ${fileCount}, Dirs: ${dirCount}`;
    } else if (command === 'whoami') {
      return Session.getActiveUser().getEmail();
    } else if (command === 'setenv') {
      PropertiesService.getUserProperties().setProperty(args[0], args[1]);
      return 'Set ' + args[0] + '=' + args[1];
    } else if (command === 'getenv') {
      return PropertiesService.getUserProperties().getProperty(args[0]) || 'Not set';
    } else if (command === 'history') {
      var history = JSON.parse(PropertiesService.getUserProperties().getProperty('COMMAND_HISTORY') || '[]');
      return history.join('\n') || 'No history';
    } else if (command === 'clear') {
      return 'CLEAR_SCREEN';
    } else if (command === 'info') {
      var root = getRootFolder();
      var size = 0, fileCount = 0;
      var search = folder => {
        var fs = folder.getFiles();
        while (fs.hasNext()) { size += fs.next().getSize(); fileCount++; }
        var folders = folder.getFolders();
        while (folders.hasNext()) search(folders.next());
      };
      search(root);
      return `Root: ${root.getName()}\nTotal size: ${size} bytes\nFiles: ${fileCount}`;
    } else if (command === 'lock') {
      var file = resolvePath(args[0], undefined, true);
      var desc = file.getDescription() || '';
      desc = desc.replace(/LOCKED:/, '') + 'LOCKED:1';
      file.setDescription(desc);
      return 'Locked ' + args[0];
    } else if (command === 'unlock') {
      var file = resolvePath(args[0], undefined, true);
      var desc = file.getDescription() || '';
      desc = desc.replace(/LOCKED:1/, '');
      file.setDescription(desc);
      return 'Unlocked ' + args[0];
    } else if (command === 'encrypt') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var content = Utilities.base64Encode(file.getBlob().getDataAsString());
      file.setContent(content);
      file.setDescription((file.getDescription() || '') + 'ENCRYPTED:1');
      return 'Encrypted ' + args[0];
    } else if (command === 'batch') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var commands = file.getBlob().getDataAsString().split('\n');
      var results = commands.map(cmd => processCommand(cmd.trim()));
      return results.join('\n');
    } else if (command === 'watch') {
      return 'Watch not supported in single execution';
    } else if (command === 'pipe') {
      var pipeIndex = cmd.indexOf('|');
      var cmd1 = cmd.substring(0, pipeIndex).trim();
      var cmd2 = cmd.substring(pipeIndex + 1).trim();
      var output = processCommand(cmd1);
      return processCommand(cmd2 + ' ' + output);
    } else if (command === 'export') {
      var file = resolvePath(args[0], undefined, true);
      if (!file.getMimeType().startsWith('text/')) return 'Not a text file';
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      var content = file.getBlob().getDataAsString().split('\n');
      sheet.getRange(1, 1, content.length, 1).setValues(content.map(line => [line]));
      return 'Exported to active sheet';
    } else if (command === 'import') {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(args[0]);
      var file = resolvePath(args[1], undefined, true);
      var data = sheet.getDataRange().getValues().map(row => row.join(' ')).join('\n');
      file.setContent(data);
      return 'Imported to ' + args[1];
    } else if (command === 'backup') {
      var target = resolvePath(args[0], undefined, true) || resolvePath(args[0]);
      var timestamp = new Date().toISOString().replace(/[:.]/g, '-');
      var dest = getCurrentFolder().createFolder(target.getName() + '_backup_' + timestamp);
      if (target.getMimeType()) {
        target.makeCopy(target.getName(), dest);
      } else {
        var files = target.getFiles();
        while (files.hasNext()) files.next().makeCopy(files.next().getName(), dest);
        var folders = target.getFolders();
        while (folders.hasNext()) {
          var sub = folders.next();
          processCommand('backup ' + sub.getName() + ' ' + dest.getName() + '/' + sub.getName());
        }
      }
      return 'Backed up to ' + dest.getName();
    } else if (command === 'echo') {
      var output = args.join(' ');
      if (output.includes('>')) {
        var parts = output.split('>');
        var text = parts[0].trim();
        var filePath = parts[1].trim();
        var file = resolvePath(filePath, undefined, true);
        file.setContent(text);
        return 'Wrote to ' + filePath;
      }
      return output;
    } else if (command === 'date') {
      return new Date().toISOString();
    } else if (command === 'sleep') {
      Utilities.sleep(parseInt(args[0]) * 1000);
      return 'Slept for ' + args[0] + ' seconds';
    } else if (command === 'alias') {
      var props = PropertiesService.getUserProperties();
      var aliases = JSON.parse(props.getProperty('ALIASES') || '{}');
      aliases[args[0]] = args.slice(1).join(' ');
      props.setProperty('ALIASES', JSON.stringify(aliases));
      return 'Set alias ' + args[0];
    } else if (command === 'systemfetch') {
      var logo = "               \n" +
                 "               \n" +
                 " =====   =====   ====   \n" +
                 " ||   |  ||     ||                 \n" +
                 " ||   |  ||===   +==+         \n" +
                 " ||   |  ||         ||        \n" +
                 " =====   ==      ====     \n" +
                 "                  \n" +
                 "              \n"+
                 "Drive File System v1.0";
      
      var user = processCommand('whoami');
      var currDir = processCommand('pwd');
      var totalSize = processCommand('du /');
      var stats = processCommand('stats /');
      var info = processCommand('info');
      var output = logo + '\n\n' +
        'User: ' + user + '\n' +
        'Current Dir: ' + currDir + '\n' +
        'Total Size: ' + totalSize + '\n' +
        stats + '\n' +
        info;
      return output;
    } else if (command === 'help') {
      var cmdList = [
        'alias name cmd', 'append file content', 'archive dir', 'backup path', 'batch cmd file',
        'cat file', 'cd [path]', 'chmod path mode', 'chown path owner', 'clear',
        'compress file', 'count path', 'cp [-r] source dest', 'cpdir source dest', 'date',
        'diff file1 file2', 'dirs', 'download file', 'du [path]', 'dump',
        'echo text [> file]', 'edit file content', 'encrypt file', 'export file', 'extract zip dest',
        'filter path ext', 'find path pattern', 'getenv var', 'grep pattern file', 'hash file',
        'head file [n]', 'history', 'import sheet file', 'info', 'join prefix dest',
        'link file target', 'ln -s target linkname', 'locate pattern', 'lock file', 'ls [-l] [path]',
        'mkdir [-p] path', 'mklink dir target', 'mv source dest', 'pipe cmd1 | cmd2', 'popd',
        'pushd path', 'pwd', 'readlink link', 'rename pattern repl path', 'rm [-r] path',
        'rmdir path', 'rmempty path', 'setenv var value', 'sleep seconds', 'sort path [field]',
        'split file size', 'stat file', 'stats path', 'sync', 'systemfetch',
        'tail file [n]', 'top [n]', 'touch file', 'tree [path]', 'truncate file size',
        'type file', 'uniq file', 'unlock file', 'upload', 'watch cmd [interval]',
        'wc file', 'whoami'
      ].sort();
      var output = 'Commands (alphabetically sorted):\n';
      var half = Math.ceil(cmdList.length / 2);
      for (var i = 0; i < half; i++) {
        var left = cmdList[i] || '';
        var right = cmdList[i + half] || '';
        output += left.padEnd(40) + right + '\n';
      }
      return output;
    } else {
      var aliases = JSON.parse(PropertiesService.getUserProperties().getProperty('ALIASES') || '{}');
      if (aliases[command]) return processCommand(aliases[command] + ' ' + args.join(' '));
      return 'Unknown command. Try "help"';
    }
  } catch (e) {
    return e.toString();
  }
}

function uploadFile(name, base64Data, mimeType) {
  var current = getCurrentFolder();
  var data = Utilities.base64Decode(base64Data);
  var blob = Utilities.newBlob(data, mimeType, name);
  current.createFile(blob);
  return 'Uploaded ' + name + ' to ' + getRelativePath(current);
}
