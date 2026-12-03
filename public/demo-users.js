export const demoUsers = [
  { id: '林晓', name: '林晓', canEdit: true },
  { id: '周北北', name: '周北北', canEdit: true },
  { id: '黄泡泡', name: '黄泡泡', canEdit: true },
  { id: '刘贝拉', name: '刘贝拉', canEdit: false }
];

export const defaultDemoUser = demoUsers[0];
export const demoReadOnlyMessage = '当前用户只有查看权限，不能修改数据。';
export const demoRoomNeedsEditorMessage = '这个房间尚未初始化，请切换到可编辑用户后打开。';

export function findDemoUser(id) {
  return demoUsers.find(user => user.id === id);
}
